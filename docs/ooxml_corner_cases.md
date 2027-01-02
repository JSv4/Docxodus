| Flags on, no values and no `w:pPrDefault` | 0 before, 8pt after | 0 → 8pt after (#1652) |# OOXML Corner Cases

## Independent stories in DrawingML groups (#1527)

A group is not one textbox. Each `wps:txbx/w:txbxContent` is an independent story,
including when the group belongs to a header or sits inside `w:ins`. For example,
these child offsets place three 100pt frames 120pt apart (all coordinates are EMUs):

```xml
<wpg:wgp>
  <wpg:cNvGrpSpPr/>
  <wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4318000" cy="381000"/>
    <a:chOff x="0" y="0"/><a:chExt cx="4318000" cy="381000"/>
  </a:xfrm></wpg:grpSpPr>
  <!-- Three wps:wsp members: off.x = 0, 1524000, 3048000;
       each ext = 1270000 by 381000 and each has its own wps:txbx. -->
</wpg:wgp>
```

| Case | Word | LibreOffice | Docxodus before / after |
| --- | --- | --- | --- |
| Three header or body stories | Not captured | All three labels | First story only; PDF refused / all three labels and source anchors |
| Nested child origin and nonuniform scale | Not captured | Mapped frames, unchanged type size | Missing stories / independent mapped frames |
| Picture or ellipse beside the stories | Not captured | All members visible | Missing members / members painted in source order |
| Rotated group text, `upright` omitted or false | Not captured | Text remains horizontal in the tested controls | First story / text follows the composed rotation |
| Reflected text and `upright="1"` | Not captured | Readable horizontal text | First story / readable text; upright cancels accumulated rotation |

`WmlToHtmlConverter.DrawingGroups.cs` visits the original member nodes, retaining owning-part
relationships and canonical paragraph anchors. It maps child coordinates into physical frames,
draws each shape beneath its HTML story, and places the group through one outer drawing anchor.
The PDF completeness check remains unchanged. Unsupported geometry preserves text but reports
layout loss and cannot claim verified source clipping. Canvas roots remain on the existing path.

Rotation and reflection compose as orthogonal transforms. Reflections reposition frames without
mirroring glyphs; upright text additionally cancels the composed rotation. Microsoft's
[bodyPr upright documentation](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.bodyproperties.upright?view=openxml-3.0.1)
defines true as independent of all transforms and omission as false. PDF matrix regressions check
these semantics directly. The eight original Willow benchmark cases use axis-aligned frames that
LibreOffice can validate; its observed rotated-text behavior is not used as an angle oracle.

This document tracks edge cases and quirks in Open XML document processing where Word's behavior differs from a strict interpretation of the specification, or where the specification is ambiguous.

## Table of Contents

1. [Numbering and Lists](#numbering-and-lists)
   - [A deeper list item keeps its parent prefix when its start continues the parent's count](#a-deeper-list-item-keeps-its-parent-prefix-when-its-start-continues-the-parents-count)
   - [List Numbering under Tracked Changes](#list-numbering-under-tracked-changes-deleted-paragraphs-dont-consume-numbers)
   - [Unresolvable Numbering vs. Removed Numbering (style indentation)](#unresolvable-numbering-vs-removed-numbering-style-indentation)
   - [`w:numberingChange/@w:original` holds at most 15 characters](#wnumberingchangeworiginal-holds-at-most-15-characters)
   - [`w15:restartNumberingAfterBreak="0"` is the absence of the setting (#1955)](#w15restartnumberingafterbreak0-is-the-absence-of-the-setting-1955)
2. [Footnotes](#footnotes)
   - [Footnote Count Discrepancy in Legal Templates](#footnote-count-discrepancy-in-legal-templates)
3. [Package Output](#package-output)
   - [Misleading Deflate Hints Cause Compression Loss](#misleading-deflate-hints-cause-compression-loss)
   - [Content cloned into another part loses its namespace declarations](#content-cloned-into-another-part-loses-its-namespace-declarations)
4. [Paragraph Layout](#paragraph-layout)
   - [`w:lineRule="auto"` is a multiple of the FONT's line box, not of font-size](#wlineruleauto-is-a-multiple-of-the-fonts-line-box-not-of-font-size)
   - [An accumulated line-spacing error can resemble a top-margin deviation](#an-accumulated-line-spacing-error-can-resemble-a-top-margin-deviation)
   - [Precision loss before auto-spacing (#1124)](#precision-loss-before-auto-spacing-1124)
   - [Cached TOC field results suppress hyperlink presentation](#cached-toc-field-results-suppress-hyperlink-presentation)
   - [`w:ind` has two spellings for each edge: `w:start`/`w:left` and `w:end`/`w:right`](#wind-has-two-spellings-for-each-edge-wstartwleft-and-wendwright)
5. [Theme Colors](#theme-colors)
   - [`w:color`/`w:fill` are a CACHE; `w:themeColor`/`w:themeFill` are the authority](#wcolorwfill-are-a-cache-wthemecolorwthemefill-are-the-authority)
6. [Tracked Drawings](#tracked-drawings)
   - [LibreOffice fails on tracked anchored header groups with text boxes](#libreoffice-fails-on-tracked-anchored-header-groups-with-text-boxes)
   - [TIFF and WMF need browser image normalization](#tiff-and-wmf-need-browser-image-normalization)
7. [Section Breaks](#section-breaks)
8. [Contributing](#contributing)

---

## Numbering and Lists

### A deeper list item keeps its parent prefix when its start continues the parent's count

**Status:** Fixed (#1845). This replaces an earlier entry, "Legal Numbering with Multi-Level
Format Strings", whose rule this fix removes.

#### Minimal XML reproducer

```xml
<!-- numbering.xml -->
<w:abstractNum w:abstractNumId="0">
  <w:multiLevelType w:val="multilevel"/>
  <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl>
  <w:lvl w:ilvl="1"><w:start w:val="4"/><w:isLgl/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/><w:lvlJc w:val="left"/></w:lvl>
</w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>

<!-- document.xml: three level-0 paragraphs, then two level-1 paragraphs, all numId 1 -->
<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Item 1</w:t></w:r></w:p>
<!-- Item 2 and Item 3 at ilvl 0, then Item 4 and Item 5 at ilvl 1 -->
```

#### Renderer comparison

Levels are listed as the paragraphs' `w:ilvl` values in order. The child level's text is
`%1.%2` in every row.

| Levels; level 0 start, level 1 start | Desktop word processor (build 16.0.20326) | Docxodus before #1845 | Docxodus now |
| --- | --- | --- | --- |
| 0 0 0 1 1; 1, 4 (with or without `w:isLgl`) | 1. 2. 3. 3.4 3.5 | 1. 2. 3. 4. 5. | 1. 2. 3. 3.4 3.5 |
| 0 0 1 1; 7, 9 | 7. 8. 8.9 8.10 | 7. 8. 9. 10. | 7. 8. 8.9 8.10 |
| 0 0 1; 1, 3 (with or without `w:isLgl`) | 1. 2. 2.3 | 1. 2. 3. | 1. 2. 2.3 |
| 0 1 1 0 1; 7, 8 (with or without `w:isLgl`) | 7. 7.8 7.9 8. 8.8 | 7. 8. 9. 8. 8.8 | 7. 7.8 7.9 8. 8.8 |
| 0 1 1 0 1; 4, 5 | 4. 4.5 4.6 5. 5.5 | 4. 5. 6. 5. 5.5 | 4. 4.5 4.6 5. 5.5 |
| 1 1; 7, 8 (no level-0 paragraph) | 7.8 7.9 | 8. 9. | 7.8 7.9 |
| 0 1 1 0 1; 7, 1 (control) | 7. 7.1 7.2 8. 8.1 | 7. 7.1 7.2 8. 8.1 | 7. 7.1 7.2 8. 8.1 |

The reference labels were read from each paragraph's list string after opening freshly
written fixtures. LibreOffice Writer 25.8.7.3 agrees on the 7/8, implicit-parent and 7/1
rows (#1845).

#### Analysis

The earlier rule treated a child level whose `w:start` was one past its parent's current
counter as a continuation of a flat list. It then formatted the child with level 0's text,
run properties and indentation, so `1. 2. 3.` followed by a child starting at 4 read `4.`.
The reference application does not use that coincidence. In every case tested, `%1` in a
child's level text showed the parent level's current counter, or the parent level's start
value when no parent paragraph had appeared yet. The child also keeps its own level's
formatting. In the `HC051` fixture, the reference application puts `3.4` at a 78pt left
indent with a 24pt hanging indent and underlines the number, as level 1 declares. Level 0
would give an 18pt indent and no underline.

The earlier entry reported `4.` for a paragraph in `NVCA-Model-COI-10-1-2025.docx`.
That document is not in the repository, and the structure recorded for it does not
reproduce the label. Built exactly as described, the paragraph reads `3.4`, as do the
`HC050`/`HC051` test fixtures written for the rule. Something the recorded structure
omits must have produced `4.` there. The rule did not fire in any of the 129 numbered
documents under `TestFiles/`.

#### Relevant code

- `Docxodus/ListItemRetriever.cs`: `RetrieveListItem` formats every paragraph with its own
  level's `w:lvlText` and counters (`GetParagraphLevel`). The per-level continuation
  tracking and its annotation are gone.
- `Docxodus/FormattingAssembler.cs` and `Docxodus/Internal/AutomaticParagraphSpacing.cs`
  read a list paragraph's run and paragraph properties from its declared level.
- `Docxodus/Internal/HtmlConversionOps.cs`: a block render still carries the live counters
  (`pt:LevelNumbers`) and no longer writes `pt:ListContinuation`. `GetEffectiveLevel` and
  `PtOpenXml.ListContinuation` remain as obsolete public members.

Tests: `DocxSessionListLevelsTests.NestedStartsKeepTheirParentPrefix`,
`HC050_DeeperItemKeepsItsParentPrefix`, `HC051_DeeperItemUsesItsOwnLevelFormatting` and
`HCO087_BlockRenderKeepsADeeperItemsParentPrefix`.

### List Numbering under Tracked Changes (deleted paragraphs don't consume numbers)

**Status:** Fixed (August 2026)
**Discovered:** 2026-08-02 (the README's NVCA voting-agreement marquee redline)
**Test:** `Docxodus.Tests/TrackedChangesNumberingTests.cs` (TCN001–TCN006)

#### The Problem

In a tracked-changes document, which paragraphs consume list numbers? A literal reading of
the numbering spec says nothing about revisions — every `w:p` with a resolvable `w:numPr`
is a list item. Rendering a comparer-produced redline that way numbers deleted, moved-away
and inserted paragraphs in one continuous sequence, so every number after a deletion
disagrees with the final document.

#### Minimal XML Reproducer

A numbered list `Alpha, Bravo, Charlie` where `Bravo` is fully deleted (content in
`w:del`, pilcrow marked deleted — the shape both `WmlComparer` and `DocxDiff` emit):

```xml
<w:p><!-- Alpha: plain list item --></w:p>
<w:p>
  <w:pPr>
    <w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
    <w:rPr><w:del w:id="1" w:author="Reviewer" w:date="..."/></w:rPr>
  </w:pPr>
  <w:del w:id="2" w:author="Reviewer" w:date="...">
    <w:r><w:delText>Bravo</w:delText></w:r>
  </w:del>
</w:p>
<w:p><!-- Charlie: plain list item --></w:p>
```

#### Renderer Comparison

| Renderer | Alpha | Bravo (deleted) | Charlie |
|----------|-------|-----------------|---------|
| Microsoft Word (All Markup) | `1.` | `2.` (struck) | `2.` |
| LibreOffice Writer (Show Changes) | `1.` | `2.` (struck) | `2.` |
| Docxodus before fix | `1.` | `2.` (struck) | `3.` |
| Docxodus after fix | `1.` | `2.` (struck) | `2.` |

#### Analysis

Word ties numbering to the **paragraph mark**. A pilcrow marked deleted
(`w:pPr/w:rPr/w:del`, or `w:moveFrom` on a move source) merges its paragraph into the
successor when the revision is accepted, so the paragraph does not survive as a numbered
item — and Word renumbers the *display* as if every change were already accepted. The
deleted paragraph still shows the value the counter holds at its position, without
advancing it; the next live paragraph shows the same value. That is the famous
"duplicate numbers next to a struck paragraph" Word renders in All Markup view, and it
is why a lawyer reading a Word redline sees final-document numbering. Inserted pilcrows
(`w:ins`/`w:moveTo`) count normally — they are part of the final document.

A second trap lives in the *styling* of the number glyph. When the paragraph **before**
a list item carries an inserted pilcrow, that can mean two very different things:

- **A split**: the ins-marked mark was inserted into *pre-existing* content (Enter
  pressed mid-paragraph with track changes on). The FOLLOWING paragraph occupies the
  newly created list position — its number is the "new" one.
- **A wholly inserted paragraph** (comparer output for a new or moved-in paragraph):
  own ins pilcrow AND all content inserted. The insertion is self-contained; rejecting
  it leaves the following paragraph untouched, so its number must NOT be styled as an
  insertion (or attributed to the revision's author).

`FormattingAssembler`'s marker-styling heuristic treated both alike, painting the
unchanged paragraph after every comparer-inserted paragraph as if its number were newly
inserted.

A comparison has one additional fact that an arbitrary tracked-changes document does not:
the resolved marker on both the original and revised paragraph. `DocxDiff` now preserves a
changed original marker in native `w:numPr/w:numberingChange[@w:original]` metadata. The HTML
tracked-changes renderer consumes it as a deleted old marker followed by an inserted current
marker, so a cascade such as `(a)` → `(b)` is visible instead of silently displaying only the
final `(b)`. For a wholly deleted or moved-from list paragraph, the same metadata keeps the
source-side marker visible rather than showing a counter value recomputed in the merged redline.

#### Relevant Code

- `ListItemRetriever.InitializeListItemRetrieverForStory` — the counting loop;
  `ParagraphMarkIsDeleted` paragraphs get their `LevelNumbers` annotation (they still
  render a struck number) but restore all forward-carried state (`previous`,
  start-override consumption, continuation tracking).
- `FormattingAssembler.NormalizeListItemsTransform` — the previous-paragraph-ins
  heuristic now requires the predecessor to carry pre-existing content
  (`IsWhollyInsertedParagraph`), and renders `w:numberingChange` as an old/new marker pair.
- `IrMarkupRenderer.StampResolvedNumberingChange` — compares the IR reader's already-resolved
  left/right markers and emits `w:numberingChange` when they differ.

The behavior is unconditional (no setting): the default HTML render path accepts
revisions before numbering runs, so only tracked-changes renders (and live
tracked-changes editing sessions) can observe it, and as-if-accepted is Word's reading
of the format.

### Unresolvable Numbering vs. Removed Numbering (style indentation)

**Status:** Fixed (September 2026, issue #821)

A paragraph whose `w:numId` is `0` has its numbering removed, and the indentation its
paragraph style supplies goes with it. The question is what happens when the numbering
reference is merely broken rather than explicitly removed.

#### Minimal XML reproducer

```xml
<!-- styles.xml -->
<w:style w:type="paragraph" w:styleId="Ind"><w:pPr><w:ind w:left="2880"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="IndDangling">
  <w:pPr><w:numPr><w:numId w:val="99"/></w:numPr><w:ind w:left="2880"/></w:pPr>
</w:style>
<!-- numbering.xml: numId 1 is a valid list; numId 2 names an abstractNum that doesn't exist -->
<w:num w:numId="2"><w:abstractNumId w:val="7"/></w:num>
<!-- document.xml -->
<w:p><w:pPr><w:pStyle w:val="Ind"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr>...</w:p>
<w:p><w:pPr><w:pStyle w:val="Ind"/><w:numPr><w:numId w:val="99"/></w:numPr></w:pPr>...</w:p>
<w:p><w:pPr><w:pStyle w:val="Ind"/><w:numPr><w:numId w:val="2"/></w:numPr></w:pPr>...</w:p>
<w:p><w:pPr><w:pStyle w:val="Ind"/><w:numPr><w:ilvl w:val="10"/><w:numId w:val="1"/></w:numPr></w:pPr>...</w:p>
<w:p><w:pPr><w:pStyle w:val="IndDangling"/></w:pPr>...</w:p>
```

#### Comparison (left indent; the style says 2in)

| Paragraph numbering | LibreOffice 25.8 | Docxodus before | Docxodus after |
|---------------------|------------------|-----------------|----------------|
| `numId 0` | 0 | 0 | 0 |
| `numId 99` (no `w:num`) | 0 | 0 | 0 |
| `numId 2` (`w:num` without its `w:abstractNum`) | numbered "1.", 0.5in | 0 | 2in |
| `ilvl 10` (out of range) | numbered, 0.5in | 0 | 2in |
| style's own `numId 99`, paragraph has no `numPr` | 2in | 0 | 2in |

Word was not available to check. LibreOffice's DOCX import is written to match Word, and its
rule is explicit in `writerfilter/dmapper/DomainMapper.cxx` (`LN_CT_NumPr_numId`): when a
paragraph's `numId` names no list ("eg. disabled numbering using non-existent numId 0"), it
zeroes the inherited left and first-line indentation. `0` is just the one numId guaranteed not
to exist. The rule applies only to a paragraph's own `numPr`, not to a style's. When the `w:num`
exists but its definition is broken, LibreOffice treats the paragraph as numbered and invents
default levels; Docxodus can't render numbering it can't resolve, so it keeps the style's
indentation, which is the part of that behaviour that is well defined.

#### Relevant Code

- `ListItemRetriever.NotAListItem` (sets `IsZeroNumId`) vs. `ListItemRetriever.MalformedNumbering`
  (doesn't). `InitializeParagraphListItemSource` picks between them by whether the numId names
  a `w:num`; a style's unresolvable numbering and a level with no `w:lvl` always get
  `MalformedNumbering`.
- `FormattingAssembler` removes the rolled-up style `w:ind` only when `IsZeroNumId` is set.

#### Open question

A style whose own `numPr` says `numId 0` still has its indentation removed. LibreOffice keeps a
style's own `w:ind` in that case but drops one inherited through `w:basedOn`. That is well-formed
numbering, not a malformed reference, and is left as is.

### `w:numberingChange/@w:original` holds at most 15 characters

**Status:** Fixed (lossy by necessity)<br>
**Issue:** #861<br>
**Tests:** `Docxodus.Tests/DocxDiffNumberingChangeOriginalTests.cs`

#### The problem

When an insertion, deletion or move shifts a list's counter, a comparison records the label each
affected item displayed before the change in `w:numberingChange/@w:original`, so a redline can
show the old number struck through beside the new one. The schema types `w:original` as a string
of at most 15 characters. Labels routinely run longer: a spelled-out number (`cardinalText`,
`ordinalText`), a letter format far into a list (`lowerLetter` repeats the letter, so item 390 is
`zzzzzzzzzzzzzzz.`), or any level whose `w:lvlText` is itself long:

```xml
<w:lvl w:ilvl="0"><w:start w:val="3500"/><w:numFmt w:val="cardinalText"/><w:lvlText w:val="%1"/></w:lvl>
...
<!-- before the fix: an item was inserted above the list's first item -->
<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/>
  <w:numberingChange w:id="3" w:author="..." w:date="..." w:original="Three thousand five hundred"/>
</w:numPr>
```

#### What the value holds

ECMA-376 Part 1 §17.13.5.28 is cited in issue #861 as describing `w:original` as the original
number, with `%1`-style placeholders standing in for level values (the spec text was not
re-checked for this entry). Word-authored files do not follow that shape: the only
Word-written examples in `TestFiles` (`RP/RP026-NumberingChange.docx`) store the displayed label
itself (`w:original="1)"`, `"2)"`). Docxodus's own reader of the value, the tracked-change list
marker in `FormattingAssembler`, also treats it as the literal old label and renders it as the
deleted marker. A placeholder encoding would therefore render as `%1` in our own HTML and would
not match what Word writes, and it cannot shorten a long literal `w:lvlText` anyway.

| Consumer | Label longer than 15 characters |
|---|---|
| Open XML SDK 3.5 validator (Office 2019) | `Sem_AttributeValueDataTypeDetailed` on `w:numberingChange` before the fix; no error after |
| Word | not verified |
| LibreOffice | not verified |
| Docxodus before the fix | stored the full label (schema-invalid) |
| Docxodus after the fix | stores the first 14 characters and `…` |

#### The fix

`IrMarkupRenderer.StampOriginalNumberingMarker` is the only writer of `w:numberingChange` in the
comparison output, and both the two-way renderer and the consolidate renderer
(`IrCompositeMarkupRenderer`, which dispatches to the same per-op emitters) reach it for aligned,
deleted and moved-away list items. It passes the label through
`IrMarkupRenderer.NumberingChangeOriginal`: a label of 15 characters or fewer is stored unchanged;
a longer one keeps its first 14 UTF-16 code units followed by `…` (U+2026), dropping a surrogate
pair that would straddle the cut. The beginning of a label is kept because that is the part a
reader recognises (`Three thousand…`), and the ellipsis marks the stored value as shortened rather
than presenting a wrong label as exact.

**The loss.** The rest of a long label is not recoverable from the output. In the redline HTML the
old marker of such an item reads `Three thousand…` rather than `Three thousand five hundred`, and a
wholly deleted or moved-away item, whose marker is taken from `w:original`, shows the shortened
label too. Current markers, the live numbering and every label of 15 characters or fewer are
unaffected.

---

### `w15:restartNumberingAfterBreak="0"` is the absence of the setting (#1955)

**Status:** Fixed<br>
**Issue:** #1955<br>
**Tests:** `Docxodus.Tests/DocxDiffNumberingRemapTests.cs` (`ARestartAfterBreakWrittenDifferently_IsNoChangeToTheList`,
`AListSetToRestartAfterEachBreak_IsTrackedAsANumberingChange`, `Consolidate_KeepsAReviewersListRestart_InACopyANewerWordSaved`)

#### The problem

Word 2013 and later write an extension attribute on each list definition they save, switched off:

```xml
<w:numbering xmlns:w="…/wordprocessingml/2006/main" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"
             xmlns:mc="…/markup-compatibility/2006" mc:Ignorable="w15">
  <w:abstractNum w:abstractNumId="0" w15:restartNumberingAfterBreak="0">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
  </w:abstractNum>
```

[MS-DOCX] 2.5.2.1 defines it as an ST_OnOff that, applied to a list definition, "specifies that numbering will
restart in the next section"; 2.2.10 requires its prefix to be ignorable, and the product notes say Word 2010 and
earlier do not have it. Switched off, it is the absence of that setting (a reading of the specification, not
checked against Word). A document written by another tool, or by an older Word, has no such attribute, so the
same list compared with a copy a newer Word re-saved had two definitions that differ in markup and not in meaning.

| Comparison | Docxodus before the fix | After |
|---|---|---|
| `Compare`, one side carries `="0"` | every paragraph of the list moved to a copy of the definition, each with a `w:pPrChange` | no change |
| `Consolidate`, a reviewer restarts the list in a copy carrying `="0"` | the restart lost: its copy took the reviewer's definition, which read as another one, so the list was not moved to it | the restart carried, credited to the reviewer |
| either, `="1"` against none | tracked as a change to the list | unchanged: tracked |

#### The fix

`PackageMerge.NormalizeAbstractNumForComparison`, the comparison form both numbering copies and the consolidate
list-agreement test use, drops the attribute when it is off and writes it as `1` when it is on (`1`, `true` and
`on` are one value). Only the comparison form changes; a copied definition keeps the markup its document wrote.

#### Other list markup that changes no numbers

The same comparison form also leaves out markup that writers add or drop on re-save without changing a number. Each
entry is a reading of ECMA-376 Part 1 (or, for the list type, of how Docxodus numbers lists after Word), not checked
against Word:

| Markup | Reading |
|---|---|
| `w:lvl/@w:tentative` | 17.9.6: a level saved but not used in the document; a consumer may redefine it without changing the content |
| `w:lvl/@w:tplc` | 17.9.6: where an application's user interface shows the level, interpreted by the application |
| `w:lvlJc w:val="left"` or `"start"` | the alignment a level has with no `w:lvlJc`. In a right-to-left list this assumes `left`, as the transitional schema writes it, means the logical start, as `start` does; that reading was not checked in Word, and Docxodus renders `left`, `start` and no `w:lvlJc` alike |
| `w:suff w:val="tab"` | the suffix a level has with no `w:suff` |
| `w:multiLevelType` other than `singleLevel` | only a single-level list numbers differently: each item takes the first level, as `ListItemRetriever` reads it |

With a reviewer's change to a list's definition now kept in `Consolidate` (#1955), any of these, written in one copy
and not the other, would otherwise read as a change to the list: on its own it moved every item to a copy of the
definition, and beside another reviewer's restart the two "changes" competed and the restart was lost. A
single-level list, a centred number and a space after the number are still changes. Markup this list does not cover
(a level's indentation or number font written differently, for example) still reads as one.

Tests: `ListWrittenWithMarkupThatChangesNoNumbers_IsNoChangeToTheList`,
`Consolidate_KeepsARestart_BesideACopyWhoseListIsWrittenOtherwise`,
`Consolidate_KeepsARestart_BesideAReviewerWhoFirstUsesALevelTheOriginalMarkedUnused`,
`ListWrittenToNumberOtherwise_IsAChangeToTheList`.

---

## Footnotes

### A source marker's inherited formatting revision can look like clipped note text (#1493)

A 10 pt Times New Roman note inherits a font revision from its paragraph style, including
the source `w:footnoteRef` run. An 11 pt Arial separator makes the final band fractional:

```xml
<!-- styles.xml -->
<w:style w:type="paragraph" w:styleId="Note">
  <w:name w:val="Note"/>
  <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
    <w:sz w:val="20"/>
    <w:rPrChange w:id="41" w:author="Example"><w:rPr>
      <w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>
    </w:rPr></w:rPrChange>
  </w:rPr>
</w:style>
<!-- footnotes.xml; ordinary body citation and continuation separator omitted -->
<w:footnote w:type="separator" w:id="-1"><w:p>
  <w:pPr><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>
    <w:sz w:val="22"/></w:rPr></w:pPr>
  <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>
    <w:sz w:val="22"/></w:rPr><w:separator/></w:r>
</w:p></w:footnote>
<w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="Note"/>
  <w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
  <w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>
  <w:r><w:t>A short note.</w:t></w:r>
</w:p></w:footnote>
```

| Renderer | Observed result |
|---|---|
| Word | No fresh capture for this case; no native Word equivalence claim. |
| LibreOffice 25.8.7.3 | All six original benchmark notes fit on one page with complete text. |
| Docxodus before the fix | Refuses the 11, 11.5 and 12.5 pt separator cases as clipped; the 12 pt, unrevised and generated-marker controls export. |
| Docxodus after the fix | All six public HTML/PDF exports retain complete note text and pass the declared PDF checks. |

The marker wrapper has zero line height. Its rectangle includes the nested revision's dotted
border even though the wrapper has no border of its own, so subtracting only its own padding and
border misses the decoration. In the original 11 pt reproduction, a 32.1875 px band has 34 px
scroll height and 32 px client height. The wrapper appears 1.671875 px below the band, while the
superscript text is 5.921875 px above its bottom. Changing the separator can bypass the integer
scroll-height precheck without changing which glyphs fit.

`measureLaidOutBottoms` in `npm/src/line-metrics.ts` measures nested inline text and child content
in one walk, shared by the body and note guards in `export-browser.ts`. Atomic boxes retain their
borders; lowered text and `display: contents` descendants remain measurable. Unboxed generated
content uses its boxed ancestor conservatively. The one-pixel tolerance and overflow precheck
are unchanged, and decorative ink may still be clipped at the band edge. Tests pair the actual
public export with fractional zoom/device scales, genuinely clipped text and images, and linear
traversal with fresh measurements after a layout change.

### Footnote Numbering Uses Raw XML IDs Instead of Sequential Display Numbers

**Status:** Fixed (December 2024)
**Discovered:** 2024-12-23
**Test File:** `Model-COI-10-24-2024.docx` (NVCA model legal document)

#### The Problem

Docxodus was displaying footnote numbers using raw XML `w:id` attribute values instead of sequential display numbers. Per ECMA-376, the `w:id` is a reference identifier (linking `footnoteReference` to footnote definitions), not the display number. Display numbers should be calculated sequentially based on the order footnotes appear in the document.

**Example:**
- Document has 91 footnotes with XML IDs 2-92 (IDs 0, 1 are reserved for separator types)
- Word/LibreOffice display: 1, 2, 3, ..., 91 (sequential)
- Docxodus (before fix): 2, 3, 4, ..., 92 (raw XML IDs)

#### ECMA-376 Specification

The ECMA-376 specification clarifies how footnote numbering works:

1. **`w:id` is a reference identifier, NOT the display number**
   - The `w:id` attribute on `<w:footnoteReference>` links to the footnote definition in `footnotes.xml`
   - IDs 0 and 1 are reserved for `separator` and `continuationSeparator` types
   - Content footnotes typically start at ID 2

2. **Display number is determined by document order**
   - The first `<w:footnoteReference>` in document flow displays as "1"
   - The second displays as "2", and so on
   - This is independent of the `w:id` value

3. **`w:customMarkFollows` attribute**
   - When present, suppresses automatic numbering
   - Used for custom footnote marks (symbols, letters, etc.)

#### The Fix

**Implementation**: Added `FootnoteNumberingTracker` class in `WmlToHtmlConverter.cs`.

**How it works**:
1. Before conversion, scan the document for all `footnoteReference` and `endnoteReference` elements in document order
2. Build a mapping from XML ID to sequential display number (1, 2, 3...)
3. Store the mapping as an annotation on the root element
4. Use the mapping when rendering footnote references (superscripts) and footnote list items

**Code changes in `Docxodus/WmlToHtmlConverter.cs`**:
- Added `FootnoteNumberingTracker` class (lines 655-681)
- Added `BuildFootnoteNumberingTracker()` method to scan document and build mapping
- Added `GetFootnoteNumberingTracker()` helper method
- Updated `ProcessFootnoteReference()` to use display numbers instead of XML IDs
- Updated `ProcessEndnoteReference()` similarly
- Updated `RenderFootnotesSection()` to order footnotes by document order and use display numbers
- Updated `RenderEndnotesSection()` similarly
- Updated `RenderPaginatedFootnoteRegistry()` for pagination mode

**Result**: Footnotes now display with correct sequential numbers (1, 2, 3...) matching Word/LibreOffice behavior.

#### References

- [ECMA-376 Part 1, Section 17.11.7 - footnoteReference](https://www.ecma-international.org/publications-and-standards/standards/ecma-376/)
- [ECMA-376 Part 1, Section 17.11.10 - footnotes part](https://www.ecma-international.org/publications-and-standards/standards/ecma-376/)

---

### `continuationNotice` Reserved Footnote Rides at a POSITIVE `w:id` (NVCA contract)

**Status:** Fixed (2026-06)
**Discovered:** 2026-06-23
**Test:** `DocxDiffFootnoteRobustnessTests.ReservedContinuationNoticeAtPositiveId_DoesNotCollideWithRenumberedRealFootnote`

#### The corner case

The reserved boilerplate footnotes are commonly assumed to occupy non-positive ids (`separator` = -1, `continuationSeparator` = 0), with content footnotes starting at id 2. But Word emits a **third** reserved note — `continuationNotice` — and the real NVCA model contract carries it at a **positive** id:

```xml
<w:footnote w:type="separator" w:id="-1">…</w:footnote>
<w:footnote w:type="continuationSeparator" w:id="0">…</w:footnote>
<w:footnote w:type="continuationNotice" w:id="1"><w:p/></w:footnote>   <!-- positive id! -->
<w:footnote w:id="2">…first content footnote…</w:footnote>
```

Any code that (a) treats a typed note as reserved/kept-verbatim and (b) renumbers *content* notes from 1 will re-mint id 1 for the first content note → a **duplicate `w:id`** colliding with `continuationNotice`. In `DocxDiff` this corrupted **every** edit of the contract (even body/format-only edits that never touch a footnote), because the post-render renumber pass (`IrMarkupRenderer.RenumberNoteIds`) walks body references and re-sequences ids in reference order.

The same classification applies to endnotes and HTML projection (#1485). An uncited
`<w:endnote w:type="continuationNotice" w:id="2"><w:p><w:r><w:t>Notice</w:t></w:r></w:p></w:endnote>`
must not become an ordinary numbered note. LibreOffice renders only the body; Docxodus
previously appended the notice. No fresh Word capture is claimed for this case.
`RenderEndnotesSection` and flow-mode `RenderFootnotesSection` now use the shared
`IsBoilerplateNote` classifier, as the paginated footnote registry already did. Explicit
`normal` and omitted types retain their existing cited/uncited behavior; paginated
footnote separator templates remain available to continuation layout.

#### Renderer comparison

| | Renders the duplicate? |
|---|---|
| Word | N/A (Word never produces the collision; it keeps content ids ≥ 2 disjoint from reserved) |
| LibreOffice | Silently drops/repairs the colliding definition on load (loss) |
| Docxodus (before fix) | Emitted two `<w:footnote w:id="1">` — schema-invalid (`Sem_UniqueAttributeValue`) |

#### The fix

`RenumberNoteIds` now starts the content-note counter **above the highest positive reserved id** (so `{-1, 0}`-only documents are unchanged, but a `continuationNotice` at 1 pushes content notes to start at 2). The renumbered range stays disjoint from the kept boilerplate ids. Relevant code: `Docxodus/Ir/Diff/IrMarkupRenderer.cs` (`RenumberNoteIds`, the `int next = …` seed).

### LibreOffice Re-Associates Footnote References to Definitions POSITIONALLY (orphaned-definition fidelity)

**Status:** Documented behavior (not a Docxodus defect)
**Discovered:** 2026-06-23 (headless-LibreOffice footnote backstop, `tools/diffharness/lo/lo_footnote_check.py`)

#### The corner case

When a document contains an **orphaned footnote definition** (a `w:footnote` whose `w:id` is no longer named by any body `w:footnoteReference` — e.g. after a paragraph carrying the reference is deleted/rewritten, leaving the definition behind), LibreOffice on import does **not** resolve the surviving reference to its definition by `w:id`. It re-associates references to definitions **positionally** (the *n*-th reference → the *n*-th definition), so it displays the *first* definition's text for the surviving reference and drops the trailing one.

This means a body that references footnote id `2` ("See Section 1.2…") with an orphaned id `1` ("Include this provision…") still present renders in LibreOffice as "Include this provision…" — the orphaned definition's text. The OOXML is fully schema-valid (unique ids, the surviving reference resolves to exactly one definition by id); Word honors the id. It is purely a LibreOffice import behavior.

#### Why this is NOT a `DocxDiff` corruption

`DocxDiff.Compare` faithfully reproduces the **right** document's footnote structure on `accept` (and the left's on `reject`). The orphaned definition is a property of the user's edited (right) document itself — the fixture/edit removed only the body *reference*, not the *definition*. Loading the `right` document and the `accept(Compare(left,right))` document in LibreOffice yields **identical** footnote rendering (same count, same text, same positional association), confirming `accept ≡ right` cross-renderer. The "wrong" text is LibreOffice's handling of that valid OOXML shape, applied equally to the target and to the diff's accept output. No loss, no repair, no divergence introduced by the engine.

#### Relevant code / verification

- `tools/diffharness/lo/lo_footnote_check.py` — headless-LibreOffice load + footnote-count/text report (the independent validity backstop).
- `DocxDiffScenarioTests.Scenario_PreservesFootnoteStructure` — the in-process id↔reference↔text round-trip oracle (asserts at the OOXML id level, immune to LibreOffice's positional quirk).

### Word's Accept of a Tracked Note Deletion Leaves a CHILDLESS `<w:footnote/>` Shell

**Status:** Documented behavior; Docxodus deliberately differs (issue #631)
**Discovered:** 2026-08-31 (while making the stateless accept reproduce the counterpart's note store)
**Test File:** `TestFiles/RP/RP050-Deleted-Footnote.docx` + its `-Accepted.docx` oracle

#### The corner case

Word represents a tracked footnote deletion by marking the citation **and the whole definition**.
Minimal reproducer (the shape `RP050-Deleted-Footnote.docx` carries, trimmed):

```xml
<!-- word/document.xml: the citation is deleted -->
<w:del w:author="Eric White"><w:r><w:footnoteReference w:id="1"/></w:r></w:del>

<!-- word/footnotes.xml: every run is deleted AND the paragraph mark is deleted -->
<w:footnote w:id="1">
  <w:p>
    <w:pPr><w:rPr><w:del w:author="Eric White"/></w:rPr></w:pPr>
    <w:del w:author="Eric White">
      <w:r><w:footnoteRef/></w:r>
      <w:r><w:delText>This is a test.</w:delText></w:r>
    </w:del>
  </w:p>
</w:footnote>
```

Accepting that deletion, per renderer:

| | Accepted `word/footnotes.xml` |
|---|---|
| Word (the `RP050-…-Accepted.docx` oracle) | separators + a **childless `<w:footnote w:id="1"/>` shell** |
| LibreOffice | removes the definition; a leftover shell would shift its positional reference→definition pairing (entry above) |
| Docxodus (since #631) | separators only — the definition is **removed** |
| Docxodus (before #631) | separators + the childless shell, matching Word byte-shape but shipping debris |

`CT_FtnEdn` requires at least one block-level child, so the shell Word writes is
schema-questionable, invisible in Word (nothing references it), and — per the
positional-re-association entry above — actively dangerous in LibreOffice.

#### What Docxodus does

`RevisionProcessor.AcceptRevisions` removes a definition that the accept left both **orphaned**
(cited before, uncited after) and **blockless** (which can only happen when every block was
deletion-marked — an unmarked paragraph always survives). That is what `DocxSession`'s resolve
paths have done since #516, it is the schema-valid form, and it makes `Accept(Compare(l, r)) ≡ r`
hold for the counterpart's note store. The reversibility sweep (`RRS001`) stays green across the
divergence — RP050 is pinned `acceptEquivalent: false` there, so the sweep asserts recovery
through the coarser story-text check rather than modeled-semantic equivalence, and neither a
childless shell nor its absence contributes story text.

#### The cited-but-stripped shape is preserved, not repaired

A definition can end up bare while its citation survives: hand-built markup (content wholly
deletion-marked, citation kept), an ordinary partial resolution (record a note, accept only the
citation's revision, then run the stateless reject over what remains), or simply the input — the
corpus genuinely contains cited childless notes (`WC064-Footnote` ships one, and
`WC063-Footnote-Mod`'s note is childless). A cited `<w:footnote/>` with no block child is
schema-degenerate under `CT_FtnEdn`, but faithful reproduction of exactly that shape is what
`Accept(Compare(l, r)) ≡ r` means for those fixtures: inserting a "repair" paragraph was tried
during #636's review round and broke the WC063/WC064 round-trips in both directions. The
orphan-scoped prune never touches a cited note, so the shape flows through resolution unchanged;
whether Word repairs it on open is Word's business, and the engine will not manufacture content
the counterpart does not have.

#### Relevant code

- `Docxodus/Internal/NoteReferenceOps.cs` (`PruneNotesEmptiedByResolution`, the blockless guard)
- `Docxodus/RevisionProcessor.cs` (accept-side capture/prune)
- `DS430`/`DS432`/`DS434` in `DocxSessionRevisionTests.cs` — the husk shapes and their fates

### `OpenXmlValidator` Does NOT Resolve Note-Body (note-in-note) References — a validation blind spot

**Status:** Documented gotcha
**Discovered:** 2026-06-23 (non-body scope fidelity audit)

#### The corner case

A footnote/endnote definition body may itself contain a `w:footnoteReference`/`w:endnoteReference` (a note that cites another note — "note-in-note"). The SDK `OpenXmlValidator` validates references in the **document body** against the notes part, but does **not** resolve references that live **inside a note definition body**. So a *dangling* nested reference (one pointing to a note id that no longer exists after renumbering) produces **zero** schema errors — the validator simply does not check it.

This is a trap for any pipeline that uses "no new `OpenXmlValidator` errors" as its footnote-integrity oracle: it will pass a document whose note-in-note references dangle. In Docxodus this masked a real `DocxDiff` bug where `RenumberNoteIds` renumbered a body-referenced note's definition (e.g. id 5 → 2) but left a nested reference to it (inside another note's body) at the stale id 5.

#### How to actually catch it

Resolve **every** `footnoteReference`/`endnoteReference` in the document — body **and** inside every note definition body — against the note part's definition ids yourself; do not rely on the validator. See `DocxDiffFootnoteRobustnessTests.AllUnresolvedFootnoteRefs` (counts unresolved references across both scopes) and the fix in `IrMarkupRenderer.RenumberNoteIds` (records each definition's old→new id and remaps nested references).

#### Wrinkle (2026-06-24): it also FALSE-POSITIVES, and the value it names follows a renumber

The blind spot is worse than "ignores them": `OpenXmlValidator` (Office2019) emits a `Sem_MissingReferenceElement` for a note-in-note reference **even when the target definition is present** (a false positive — observed on `TestFiles/DD/DD001-DenseBookmarkXrefFootnote.docx`, whose footnote 2 cites footnote 5, where 5 exists). The error's `Description` embeds the *reference value* (`…The reference value is '5'.`). So when `DocxDiff` **correctly** compacts a gapped note id (5 → 4), the validator's false positive simply re-emits with the new value (`'4'`), at the same part/path.

This is a trap for a schema-error oracle that diffs validator output across input↔output keyed on the description: the input copy (`'5'`) and output copy (`'4'`) look like *different* errors, so the legitimate renumber is mis-counted as a NEW defect. `DocxDiffBookmarkRealDocTests.SchemaErrors` defends against this by keying on `{Id}@{Part.Uri}` + a *value-normalized* description (`'\d+'` → `'#'`); genuine new dangling references in a different part are still surfaced, and real note-in-note resolution is checked structurally by the `UnresolvedNoteRefs` oracle (which does not consult the validator at all).

---

## Comments

### Comment threading is keyed on `w14:paraId`, NOT the comment `w:id` (and a dedup clone must carry its own paraId)

**Status:** Documented behavior + design note (comment fidelity campaign)
**Discovered:** 2026-06-24 (`DocxDiffCommentStructureTests`, headless-LibreOffice comment oracle `tools/diffharness/lo/lo_comment_check.py`)

#### The corner case

A threaded comment reply is linked to its parent **not** by the comment's `w:id`, but by the `w14:paraId` of the comment-definition paragraph: `commentsExtended.xml` carries `<w15:commentEx w15:paraId="…" w15:paraIdParent="…">` where both values are `w14:paraId`s of `<w:comment>/<w:p>` elements in `comments.xml`. Both Word and LibreOffice resolve "which comment is a reply to which" purely through this paraId graph. So renumbering a comment's `w:id` (as the `DocxDiff` dedup does for the del/ins copies of a rewritten commented paragraph — the comment analogue of the bookmark renumber-collision) does **not** by itself break threading.

The trap is in the **reverse** direction. When `DocxDiff` clones a comment definition to give the deleted (reject-side) copy a fresh `w:id`, a naive clone either (a) **duplicates** the original's `w14:paraId` — two comments now claim the same threading key — or (b) **strips** the paraId to avoid that duplicate, which silently severs the clone from `commentsExtended` so a **reject-side threaded reply dangles** (its `paraIdParent` no longer names a comment with that paraId). Both are wrong: (a) is ambiguous, (b) loses the reply→parent link on reject.

#### The fix

`IrMarkupRenderer.NormalizeComments` (phase B) gives each dedup clone a **fresh** `w14:paraId` (from the package-wide `CommentOps.ParaIdAllocator`, issue #1170) *and* clones the matching `commentsExtended`/`commentsIds` entry under the fresh paraId (`CloneThreadingEntryForParaId`), preserving `paraIdParent`. So the reject-side clone keeps its own threading link, exactly as the accept-side original keeps the unchanged one. Verified independently: `lo_comment_check.py` enumerates LibreOffice `Annotation` fields and asserts every reply's `ParentName` names a loaded comment — the dense fixture's Compare output reports 2 threaded replies (original + clone), both resolving.

#### `OpenXmlValidator` does NOT flag a duplicate `w14:paraId` (a second comment-threading blind spot)

Like the note-in-note blind spot above, the SDK `OpenXmlValidator` (Office2019) does **not** validate `w14:paraId` uniqueness across comment definitions — a document with two `<w:comment>/<w:p>` sharing one paraId is "schema-valid" to the validator but ambiguous to Word's/LibreOffice's threading resolver. So "no new validator errors" is **not** sufficient to prove comment-threading integrity; assert paraId/threading structurally (`DocxDiffCommentStructureTests.AnchorProjection` resolves each reply's parent through the paraId graph and checks `accept ≡ right` / `reject ≡ left` on the resolved-parent text).

#### `w14:paraId` is package-unique and lies in `[1, 0x80000000)`; a durable id has no validator bound (issue #1170)

A `w14:paraId` names one paragraph in the whole package — body, headers, footers, notes, comments and the glossary document — and the comment threading parts (`commentsExtended`, `commentsIds`) key their entries on the comment paragraphs' values. A comparison output mixes paragraphs and comments from two packages, so three things can collide: a dedup clone numbered from the comments part alone can take an id a body, header, note or glossary paragraph already holds; a paragraph or block wrapper replaced whole keeps the source's paraIds in both its deleted and its inserted copy; and a right-added comment can bring a paraId that the left uses for a different paragraph or comment.

The SDK `OpenXmlValidator` (Microsoft365) checks the value range though not uniqueness: on both `w14:paraId` and `w14:textId` it reports `MinExclusive` for `00000000` and `MaxExclusive` ("must be less than 80000000") for `80000000` and above. So an allocator that hands out "max + 1" breaks the schema once a package holds `7FFFFFFF`. It reports nothing for any `w16cid:durableId` value (`00000000`, `80000000` and `FFFFFFFF` all pass).

Docxodus: `CommentOps.ParaIdAllocator` scans every paraId-bearing part plus the threading keys and mints one past the largest id below `0x80000000`, falling back to the lowest free value; `NextDurableId` does the same below `0x7FFFFFFF`. `MergeRightCommentDefinitions` re-mints a right-added definition's paraId when the output's comments or threading already use it, re-keying its threading entries with it, and gives its `commentsIds` entry a fresh durable id when the output already uses its own. (Docxodus merges no `commentsExtensible` (`w16cex`) entries, so there is nothing to re-key there.) A last render pass, `ParagraphIds.MakeUnique`, then renames any remaining duplicate story paragraph (comment definitions and threading keys are read first and keep their values; nothing refers to a story paragraph's paraId). `w14:textId` is left alone: it is a version identifier for the paragraph's text, not an identity, so the validator's range check is the only constraint enforced on it here.

#### A reply added in the revision names its parent by the revision's paraId (issue #1312)

The redline's comment definitions are the original's. A reply the revision adds is merged in with its own `commentsExtended` entry, whose `w15:paraIdParent` is the paraId the **revised** package gives the parent comment. Nothing makes that value the original's: a tool that writes no comment paraIds leaves the original's root without one, and an editor that renumbers paraIds on save gives the same comment a different value in each version. Minimal reproducer (original, no `commentsExtended` part):

```xml
<w:comment w:id="0" w:author="Ann"><w:p><w:r><w:t>Root comment.</w:t></w:r></w:p></w:comment>
```

The revision adds `<w:comment w:id="1">` with `w14:paraId="00000002"`, gives the root `w14:paraId="00000001"`, and threads `<w15:commentEx w15:paraId="00000002" w15:paraIdParent="00000001"/>`.

| | Redline root paraId | Reply's `paraIdParent` | Reply in `ListComments` |
|---|---|---|---|
| Docxodus before | none | `00000001` (names nothing) | top-level |
| Docxodus after | freshly minted | that minted paraId | under the root |

Word was not measured. Adopting the revised paraId for the root is not a fix: when the original already gives that value to another comment, the reply would thread under that comment, or the original comment would be renamed and lose its own entry and resolved state to the root. `MergeRightCommentDefinitions` (`LinkRepliesToOriginalParents`) instead follows the parent through its comment id, which `CommentOps.AlignIds` has aligned between the inputs by author, date and text, and re-points the reply at the output definition's own paraId, minting one when it has none. A reworded root is a different comment by that identity, so the redline deletes the original's and inserts the revision's, and the reply threads under the inserted one as before.

Threading and resolution are not tracked changes, and the redline's definitions are the original's, so only the link of a reply the revision **adds** is translated. A comment the original already holds keeps the original's state: no entry in the original means open and top-level, and the redline states exactly that, even when the revision resolved it or threaded it under another original comment. This also makes a consolidation independent of reviewer order. When two original comments share author, date and text, the id alignment may pair them crosswise, so a reply to one of them lists top-level rather than under a guess. Finally, every comment with a paraId gets its own entry in each threading part the redline has (`CompleteCommentThreadingEntries`), since either input may lack a part the other brings.

#### v1 limitation: cross-document comment id / paraId collision (independent documents only)

The comment merge (`MergeRightCommentDefinitions`) and collapse assume a comment present in both sides carries the SAME `w:id` — true when the two inputs are two versions of ONE document (Word never reassigns a comment's id, so an edited doc's comment ids are stable). Two **independent** documents that each happened to assign `w:id="0"` to a DIFFERENT comment anchored on the same text, are out of v1 scope: the cross-document case can leave `accept` showing the left comment's text (the right definition is not re-id'd and merged). (A right-added comment whose `w14:paraId` collides with a left one's is handled: it takes a fresh paraId, issue #1170.) The output stays schema-valid and every reference resolves to exactly ONE comment (the `(C)` backstop guarantees that) — it is a content/threading-attribution gap, not a structural corruption, and it does not arise from the diff/review workflow the engine targets (before/after of one document). Re-id'ing right-sourced markers for a genuinely independent-document merge is a follow-on.

#### Unchanged comment ⇒ single BARE range (mirrors bookmarks)

A comment present in both sources whose anchored text is **un**edited collapses (phase A) to a single bare `commentRangeStart`/`End`/`commentReference` (no `w:ins`/`w:del` wrapper) so it survives **both** accept and reject — the same identity-aware collapse `NormalizeBookmarks` does. A right-**added** comment's bare markers (which landed in equal content) are instead wrapped in `w:ins` (phase A2) so the comment toggles with its side and does not leak into the reject (`reject ≡ left`); a left-**deleted** comment's are wrapped in `w:del`. LibreOffice drops a `commentReference` whose `w:comment` definition is missing (its own dangling-comment signal), so the oracle's clean load + refresh-stable comment count is the cross-renderer confirmation that every reference resolves.

---

## Table/Cell Width as Percent-Suffixed String (`w:tblW` / `w:tcW` with `w:type="pct"`)

**Status:** Fixed (2026-05) — Issue #210

### Symptom

`WmlToHtmlConverter.ConvertToHtml` (`convertDocxToHtml` in the npm wrapper) threw
`FormatException` — `Conversion failed: Format_InvalidStringWithValue, 100%` —
for any document whose table or cell width was a percentage.

### Minimal XML reproducer

```xml
<w:tbl>
  <w:tblPr>
    <!-- percent-suffixed string form -->
    <w:tblW w:w="100%" w:type="pct"/>
  </w:tblPr>
  <w:tr>
    <w:tc>
      <w:tcPr><w:tcW w:w="50%" w:type="pct"/></w:tcPr>
      <w:p><w:r><w:t>Item</w:t></w:r></w:p>
    </w:tc>
  </w:tr>
</w:tbl>
```

### The corner case

The `w:w` attribute on `w:tblW` / `w:tcW` has schema type `ST_TblWidth`
(a union over `ST_MeasurementOrPercent` + `ST_DecimalNumber`). Under
`w:type="pct"` the value may be expressed **two** schema-valid ways:

| Form | Example | Meaning |
|------|---------|---------|
| Integer (fiftieths of a percent) | `w:w="5000"` | 5000 / 50 = 100% |
| Percent-suffixed string | `w:w="100%"` | a literal 100% |

Microsoft Word writes the integer-fiftieths form. The widely used `docx`
JavaScript library writes the **percent-suffixed string** form for
`WidthType.PERCENTAGE` — both are schema-valid, but Docxodus only handled the
integer form, casting the attribute straight to `int`. `(int)"100%"` throws.

### Renderer comparison

| Width markup | Word | LibreOffice | Docxodus (before) | Docxodus (after) |
|--------------|------|-------------|-------------------|------------------|
| `w:w="5000" w:type="pct"` | 100% | 100% | `width: 100%` | `width: 100%` |
| `w:w="100%" w:type="pct"` | 100% | 100% | **throws** | `width: 100%` |
| `w:w="9000" w:type="dxa"` | 450pt | 450pt | `width: 450pt` | `width: 450pt` |

### Relevant code

`Docxodus/WmlToHtmlConverter.cs` — `ParseTblWidthValue(XAttribute, out bool isExplicitPercent)`
centralizes the parse and is called from `ProcessTable` (table-level `w:tblW`)
and the cell-processing path (`w:tcW`). When the raw value ends with `%`,
`isExplicitPercent` is set and the number is treated as a literal percentage;
otherwise a `pct` value is divided by 50 (fiftieths -> percent) as before.
Non-numeric values return `null` and are skipped instead of throwing.

### Tests

`Docxodus.Tests/HtmlConverterTablePercentageWidthTests.cs`
(`HcTablePercentageWidthTests`).

---

## DocxDiff: zero-width markers that are NOT diff tokens (bookmarks, field plumbing, soft hyphens)

### Symptom

Diffing two DOCX with `DocxDiff` and editing a paragraph that carries a bookmark, a `REF`/`PAGEREF` field,
or a `w:noBreakHyphen`/`w:softHyphen`/`w:sym` produced output where, after accept or reject:

- a `w:bookmarkStart`/`w:bookmarkEnd` was **dropped** (orphaning the bookmark, dangling every
  `w:hyperlink @w:anchor` and `REF`/`PAGEREF`/`NOTEREF`/`HYPERLINK \l` reference that targets it),
- the same bookmark **id was duplicated** across the `w:del` and `w:ins` copy (`Sem_UniqueAttributeValue`),
- a whole `REF` **field vanished** when the text *before* it was edited, and
- a body character was **dropped** next to a non-breaking/soft hyphen (the reject of a
  "Company‑Controlled Intellectual" run lost the "I").

The SDK `OpenXmlValidator` caught only the duplicate id; the dropped marker / dropped field / dropped char are
schema-valid (the validator does not resolve cross-references), so they require a STRUCTURAL round-trip oracle
(bookmark id↔name↔reference integrity + body-text `reject ≡ left` / `accept ≡ right`).

### The corner case

The IR diff engine reconstructs an edited paragraph by **slicing the SOURCE run-level XML** at character
offsets the **token diff** decided. A run-level element is one of three kinds with respect to that offset
math:

| element | IR / tokenizer treats it as | source slicer must treat it as |
|---|---|---|
| `w:t` text | N chars | N chars (splittable) |
| `w:bookmarkStart`/`End`, `w:fldChar`, `w:instrText` | **dropped / 0 chars, NOT a token** | **0 chars but ALWAYS emitted** |
| `w:noBreakHyphen`/`w:softHyphen`/`w:sym` | **1 char of text** (e.g. U+2011) | **1 char** |

Two distinct bugs followed from violating that table:

1. **Boundary drop.** Because a bookmark/field marker is *not a diff token*, the token-driven
   boundary-ownership flags (`includeStart/EndZeroWidth`) were blind to it, so a marker sitting exactly at an
   edit boundary was claimed by neither adjacent op and disappeared. Fix: flag these markers `AlwaysKeep` in the
   slicer (taken anywhere in `[start,end]`), then reconcile context in post-render passes (`NormalizeBookmarks`,
   `NormalizeFields`).
2. **Off-by-one.** `w:noBreakHyphen`/`w:softHyphen`/`w:sym` ARE one character in the IR (the reader emits an
   `IrTextRun`), so the tokenizer counts them — but the slicer counted them as zero-width. Every such element
   shifted the slice by one and dropped an adjacent character. Fix: the slicer advances the char counter by one
   for them, matching the IR.

A bookmark/field present in BOTH documents is *unchanged by the edit* (only the surrounding text moved), so its
correct representation is a single **bare** (untracked) pair that survives both accept and reject — NOT a
tracked `w:ins`/`w:del` copy. `NormalizeBookmarks`/`NormalizeFields` collapse to that; a wholly inserted/deleted
bookmark or field keeps its revision context. Where no one place serves both documents, as when a bookmark moved to
other text, it is stored once per document, tracked (issue #1957). Bookmarks nested in opaque content (`m:oMath`, `w:drawing`) are
deliberately left untouched — they are part of that element's canonical content hash, so renumbering them would
break `reject ≡ left`.

### Word vs LibreOffice

No genuine Word-vs-LibreOffice *divergence* was found for bookmark/cross-reference handling: with the fixes,
both the bookmark structural round-trip and (per the `lo_bookmark_check.py` oracle design) LibreOffice's own
`GetReference` field resolution agree that every reference resolves. The one non-divergent quirk worth noting:
the strict ECMA-376 schema rejects `<w:w w:val="0">` (character scale 0), which the real NVCA COI source carries
65× and which Word writes and tolerates — the diff merely relocates those runs, so it is a *source* quirk, not a
diff defect (it appears identically when validating the input).

### Relevant code

- `Docxodus/Ir/Diff/IrMarkupRenderer.cs` — `SourceRunModel` (`AlwaysKeep`/`FieldPlumbingKeep`, the 1-char
  hyphen/sym segment), `NormalizeBookmarks`, `NormalizeFields`, `ExpandFieldForRevision`.
- `Docxodus/Ir/IrReader.cs` — `EmitRunChild` (N7/N8: `noBreakHyphen`/`softHyphen`/`sym` → 1-char `IrTextRun`).
- `Docxodus/WmlComparer.cs` — `AddNumberingChildInSchemaOrder` (numbering-merge child order).

### Tests

`Docxodus.Tests/DocxDiffBookmarkStructureTests.cs` + `DocxDiffBookmarkFixtures.cs` (synthetic corpus),
`DocxDiffBookmarkRealDocTests.cs` (real NVCA COI/SPA), and the `bkmk-struct` column + `lo/lo_bookmark_check.py`
oracle in `tools/diffharness`.


---

## Bookmarks and comment ranges between blocks (siblings of `w:p`)

### Symptom

A `w:bookmarkStart`/`w:bookmarkEnd` (or `w:commentRangeStart`/`End`) written directly in the body, a table cell
or a block wrapper's content vanished from a `DocxCompare`/`DocxDiff` redline, and `RevisionProcessor` accept
and reject removed it even from a revision-free document (issue #1149). Word writes a bookmark that spans whole
paragraphs, or a table, this way; the WmlComparer-era fixture `TestFiles/WC/WC-BodyBookmarks-After.docx` has 916
such markers.

### Minimal reproducer

```xml
<w:body>
  <w:bookmarkStart w:id="7" w:name="Article"/>
  <w:p><w:r><w:t>Alpha</w:t></w:r></w:p>
  <w:p><w:r><w:t>Bravo monthly</w:t></w:r></w:p>   <!-- revised: "Bravo weekly" -->
  <w:bookmarkEnd w:id="7"/>
</w:body>
```

### The corner case

The schema allows the range markers (`EG_RangeMarkupElements`) and the run-level revision wrappers `w:ins`/
`w:del` (`EG_RunLevelElements`) directly in every block stream: `CT_Body`, `CT_Tc`, `CT_SdtContentBlock`,
`CT_CustomXmlBlock`, notes, headers and footers. So a marker one document has between blocks can be tracked
right where it sits, `<w:ins ...><w:bookmarkStart .../></w:ins>` as a sibling of `w:p`, and the Open XML SDK
validator accepts that. Accept unwraps such a `w:ins` and drops such a `w:del`; reject does the reverse.

| Behaviour | Word | LibreOffice 25.8 | Docxodus |
|-----------|------|------------------|----------|
| Loads a body-level bookmark | yes (Word writes this shape) | yes (counted as a bookmark) | yes |
| Loads a body-level or cell-level `w:ins`/`w:del` around a bookmark | yes: opens with no repair prompt and lists the bookmark | yes, as a plain bookmark | writes it for a one-sided marker |
| Accept all / reject all removes a tracked bookmark | no: after Reject All Changes both the deleted-side and the inserted-side bookmark are still listed | no: LibreOffice keeps the bookmark either way, and does the same for a `w:ins`-wrapped bookmark inside a paragraph | yes (`RevisionProcessor`) |
| Accept/reject of a revision-free document keeps a body-level bookmark | not verified | yes | yes since #1149 (before: dropped) |

LibreOffice was checked with `tools/diffharness/lo/lo_bookmark_check.py` (every bookmark loads, every `REF`
resolves) and with `.uno:AcceptAllTrackedChanges`/`.uno:RejectAllTrackedChanges` on the redlines. Its bookmarks
are not revision-aware, so a one-sided bookmark survives both of its resolutions; that is not specific to
block-level markers. Word behaves the same way: it opened a redline with a deleted bookmark tracked directly in
the body and an inserted one tracked directly in a table cell without complaint, kept both through Reject All
Changes, and opened a three-reviewer consolidated redline of the same shape. Neither application loses a
bookmark Docxodus tracks this way; only Docxodus's own accept and reject resolve it per side.

So a bookmark that moved to other text, which the redline stores once per document (issue #1957), stays there twice
after their own Accept All or Reject All:

```xml
<w:p><w:del ...><w:bookmarkStart w:id="1" w:name="_Ref"/></w:del><w:r><w:t>Alpha stays.</w:t></w:r><w:del ...><w:bookmarkEnd w:id="1"/></w:del></w:p>
<w:p><w:ins ...><w:bookmarkStart w:id="2" w:name="_Ref"/></w:ins><w:r><w:t>Omega stays.</w:t></w:r><w:ins ...><w:bookmarkEnd w:id="2"/></w:ins></w:p>
<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:fldSimple w:instr=" REF _Ref \h "><w:r><w:t>Alpha stays.</w:t></w:r></w:fldSimple></w:p>
```

LibreOffice leaves the name to the copy that comes first in the document,
whichever side it is from, and calls the other `<name> Copy 1`; cross-references can then reach the wrong text. A
single copy at the revised place would suit their Accept All, but no application could then restore the original's.

### Docxodus code

- `RevisionProcessor.AcceptDeletedAndMoveFromParagraphMarksTransform` rebuilt each block stream from its
  paragraphs and tables only, dropping every other child. It now keeps them (`LooseChildrenOfBlockStream`) in
  front of the block they preceded; a marker between paragraphs that a deleted paragraph mark merges goes inside
  the merged paragraph, unless only deleted content precedes it.
- `RevisionProcessor.ReverseRevisionsTransform` reversed a `w:ins`/`w:del` only under a paragraph or run
  container; a block stream (`IsRunLevelRevisionParent`) now counts too.
- The IR still leaves the markers out (rule N3). `IrMarkupRenderer.PlanBlockLevelMarkers` and
  `PlanCompositeBlockLevelMarkers` put them back; see *Block-level markers* in
  `docs/architecture/ir_diff_engine.md`.

---

## DocxDiff: renumbered one-word entry labels (#1817)

**Status:** Opt-in setting (`minimumAnchorWordCount`); the default is unchanged.

### Symptom

Some documents give each entry a label paragraph that holds only its number, followed by the
entry's text. Inserting or removing an entry renumbers every later label. Every label is unique
in both documents, so the default comparison anchors on the labels and reports the surviving
entry text as moved.

### Minimal reproducer

```xml
<!-- original: five entries -->
<w:p><w:r><w:t>R1</w:t></w:r></w:p>
<w:p><w:r><w:t>Chalk outlines the roof.</w:t></w:r></w:p>
<w:p><w:r><w:t>R2</w:t></w:r></w:p>
<w:p><w:r><w:t>Copper covers the sill.</w:t></w:r></w:p>
<w:p><w:r><w:t>R3</w:t></w:r></w:p>
<w:p><w:r><w:t>Slate protects the wall.</w:t></w:r></w:p>
<!-- R4 "Glass encloses the porch.", R5 "Oak supports the floor." -->

<!-- revised: "Felt cushions the bracket." becomes the second entry, so the old R2..R5
     entries are now R3..R6 -->
```

The removal case swaps the two documents. A control appends the new entry as R6 instead.
The inputs are the `redline-numbered-entry-*` pairs in the fidelity bench.

### Comparison

| Case | Docxodus default | Docxodus, `minimumAnchorWordCount: 2` | Desktop word processor (build 16.0.20326), word level | Desktop word processor, character level | LibreOffice Writer 25.8.7.3 |
| --- | --- | --- | --- | --- | --- |
| Entry inserted | Three surviving entry texts tracked as moved; R6 inserted at the end | Entry texts untracked; the new entry inserted; R3→R4, R4→R5 and R5→R6 edited in place | Entry texts untracked; the new entry inserted; each renumbered label is a deleted label paragraph followed by an inserted one | Entry texts untracked; the new entry inserted; each label edited in place (`R` kept, digit replaced) | Entry texts untracked; each renumbering is a separate inserted and deleted label paragraph |
| Entry removed | Labels R3, R4 and R5 tracked as moved; R6 deleted | Entry texts untracked; the entry deleted; labels edited in place | Entry texts untracked; the entry deleted; label paragraphs deleted and inserted | Entry texts untracked; the entry deleted; labels edited in place | Three surviving entry texts marked changed, with move markup |
| Entry appended (control) | One insertion | One insertion | One insertion | Not measured | One insertion |
| One-word paragraph moved ("Scope" from first to third) | Move | Move (a deletion and an insertion before #1817's review) | Move | Not measured | Not measured |
| Two-word paragraph moved ("Payment Terms") | Move | Move | Move | Not measured | Not measured |

Nothing in either reference application reported an entry's text as moved after an insertion.
Accepting and rejecting every redline in the table gives the revised and original text.

### Analysis

The desktop word processor aligns on the longer entry texts. It does not pair the identical
`R3` labels across the inserted entry when that would cost the alignment of the text around
them. The label left in each gap is then paired with the label across from it. Docxodus
anchors every paragraph that is unique in both documents, so the one-word labels win and the
entry texts become moves.

A minimum of two words keeps the labels out of the anchor set. Each label then pairs with the
label in the same gap and is edited in place, which is the structure the desktop word processor
writes at character level. The default stays at zero because the same application does treat a
one-word paragraph as movable: a moved one-word heading is reported as a move. Under the
minimum, a paragraph that is exact (same text and formatting) and unique in both documents is
still reported as a move when the gap fill leaves it deleted on one side and inserted on the
other. In the entry shape a label never ends up that way, because the label it would match is
already paired in place.

Inside an edited label the desktop word processor writes the deletion before the insertion.
Docxodus writes the insertion first for every replacement, with or without this setting.
Accepting and rejecting are unaffected.

### An edited entry beside the renumbering (#1892)

Keeping the labels off the spine was not enough when an entry is added or removed and a later
entry's text is also edited. The edited text is not exact, so it is not an anchor either, and
the gap around it holds, for an entry added before it:

| Original | Revised |
| --- | --- |
| `R3` | `R4` |
| Slate protects the wall. | Slate covers the wall. |
| `R4` | `R5` |

The gap fill pairs the identical `R4` labels first, then the edited texts by similarity. The
two pairs cross: `R4` comes after the text in the original and before it in the revision. The
crossing cut that keeps the in-place pairs in order (`EnforceInPlaceOrderMonotonicity`)
weighed an exact pair above an edited one, so it kept the labels and released the text, which
was then deleted whole and inserted again. The leftover `R3` labels became a move. This held
for an entry removed before the edited one too, in either comparison direction and inside a
table cell.

Under the minimum, a paragraph below it is weaker evidence of where the documents line up, as
the caller has said. In that cut a pair of two labels (paragraphs with words, but fewer than
the minimum) now counts as one block instead of two, so one label pair never outweighs a pair
of real content, an edited one included, while several still outweigh one paragraph that moved
past them; a pair of two blank lines between entries counts for no blocks, as an unchanged pair
of blank spacers already did. The edited text keeps its pair and the label pair is released.
Then each part of a gap, between two in-place pairs, that holds a label left deleted and one
left inserted that differ only in their numbers (each run of digits read as one numeral, in the
text the tokenizer reads, so a SEQ field's result counts) is
filled again by the ordinary gap fill: `R3` meets `R4` there and `R4` meets `R5`, and each is
edited in place as it is beside an unchanged entry. The same refill places the labels when two
adjacent entries are added or removed together and no label crossed anything. Labels that
differ in more than their numbers are not renumbered: a one-word heading that moved past an
edited paragraph keeps its move, and one renamed to a new word stays a deletion and an
insertion.

Without the minimum nothing changes. Under it, the repository's `DiffFuzzer` comparisons
(seeds 1–1500 at minimums 2 and 3) and the 184 comparisons of the `TestFiles/WC` pairs at
minimum 2 gave byte-identical redlines. A label can still show as moved where entries were
both added and removed, or removed on both sides of a kept one, in the same stretch: the kept
entry's label is then the same paragraph in a new position. Lettered and roman-numeral labels
(`(a)`, `iv.`) are not read as numbers, and a label that is only a number (`12`, `12.`) whose
digits are formatted differently (one bold, one not) still shows as moved, as before.

### Relevant code

- `Docxodus/Ir/Diff/IrBlockAligner.cs`: the minimum check in `CollectAnchors` and the pass
  before `DetectCrossGapMoves` that turns a recorded exact pair into a move;
  `EnforceInPlaceOrderMonotonicity`, which under the minimum weighs a pair of blank
  paragraphs as a blank spacer and a pair of labels as one block, and `RefillShortLeftovers`.
- `Docxodus/Ir/Diff/IrBlockSimilarity.cs`: `HasAnchorWords` counts a word split across
  formatting runs once.

### Tests

- `DocxDiffTextMoveTests.ShortNumberLabelsCanFollowTheirEntryText` and
  `ShortHeadingMoveSurvivesTheAnchorMinimum`
- `IrBlockAlignerTests.FormattedLabelUsesTheSameAnchorThresholdInEitherDirection` and
  `ShortExactParagraphMovesUnderAnyAnchorMinimum`

---

## DocxDiff: `PreAcceptInputRevisions` accept-all flattens prior authorship

**Status:** Documented (2026-06) — the `revisionsInInput` campaign.

### The corner case

This is not a Word-vs-spec divergence but a **lossy-by-design transformation** worth pinning, because "just
accept-all both sides, then diff" looks innocent and is not. When an input is itself a redline (carries
un-accepted `w:ins`/`w:del`/`w:moveFrom`), DocxDiff's default already diffs the **accepted view** (rule N13 —
`IrReader` runs `RevisionView.Accept` before building the IR), so the produced *body* carries only the new
diff's revisions. But the output package is cloned on the LEFT input and only the body (+ changed notes) is
rebuilt, so pre-existing revision markup in **carried-over parts** (headers/footers, unchanged
footnotes/endnotes, styles, comments) is passed through verbatim. The opt-in
`DocxDiffSettings.PreAcceptInputRevisions` eliminates that by accepting BOTH whole inputs first (cleaning the
body, headers/footers, notes, and styles — the parts `RevisionProcessor.AcceptRevisions` processes; a tracked
change inside a comment *definition* or a glossary/building-blocks entry is NOT touched, since
`RevisionProcessor.AcceptRevisions` does not process the comments part or the `GlossaryDocumentPart`) — but
accept-all itself has two honest costs that a caller must understand before enabling it.

### Minimal XML reproducer

An input whose header carries a prior reviewer's tracked insertion (identical on both diff sides, so a pure
carry-over, not a diff):

```xml
<!-- left.docx and right.docx both contain this header part -->
<w:hdr>
  <w:p>
    <w:r><w:t xml:space="preserve">Header </w:t></w:r>
    <w:ins w:id="99" w:author="OldReviewer" w:date="2020-01-01T00:00:00Z">
      <w:r><w:t>CONFIDENTIAL</w:t></w:r>
    </w:ins>
  </w:p>
</w:hdr>
```

### Behavior table

| Setting | Output header | `accept(result)` header | `reject(result)` header | Round-trip in header? |
|---|---|---|---|---|
| default (`PreAcceptInputRevisions = false`) | `<w:ins author="OldReviewer">CONFIDENTIAL</w:ins>` **(leaked verbatim)** | `Header CONFIDENTIAL` | `Header ` (**leaked ins rejected → text dropped**) | **No** — `reject ≠ accept-view(left)` |
| `PreAcceptInputRevisions = true` | `Header CONFIDENTIAL` (plain, accepted) | `Header CONFIDENTIAL` | `Header CONFIDENTIAL` | **Yes** |

Word and LibreOffice behave the same on the *outputs* — there is no renderer divergence here. The divergence is
between the default's leaked, non-round-tripping header and the flag's clean one.

### Analysis — the two honest costs of accept-all

Even with the flag fixing the leak/round-trip, accept-all is opinionated and lossy and must not be enabled
silently:

1. **It flattens pre-existing authorship and change boundaries.** Accepting collapses each input's own tracked
   changes into final text. `OldReviewer` (and *where* their edit began/ended) is gone from the result; the
   output's authorship reflects only the new diff. You cannot recover "who edited what" afterward.
2. **"Accept all" is itself a policy.** Leaving a change in tracked form is how a reviewer defers or rejects it;
   accept-all overrides that, materializing every insertion and dropping every deletion regardless of the prior
   reviewer's intent. If the inputs' in-flight revisions must be preserved or re-adjudicated, resolve them by an
   explicit policy first, then diff — do not reach for `PreAcceptInputRevisions`.

### The Word-Combine alternative — `PreserveInputRevisions` and the one-sided Reject All

Word's **Combine** does neither the default's leak nor the flag's flatten: it **preserves** the inputs'
pre-existing tracked revisions in its output verbatim (original author/date markup intact) while the
text diff is computed over the accepted view. Verified against Word-oracle outputs that were later identified
as Combine-shaped: an input with 176 revisions by another author keeps them in the result alongside the fresh
revisions. (Word's **Compare** treats them as accepted instead — the flatten above.)
`DocxDiffSettings.PreserveInputRevisions` reproduces this (equal blocks + whole-block inserts, in the body
and in footnote/endnote bodies, in v1; it WINS
over `PreAcceptInputRevisions` when both are set). When the left document carries pending revisions of its
own, the right document's are not preserved on their own, which would keep one side's history and flatten
the other's: only a block whose two originals carry the same pending change keeps it, and a paragraph or
table whose pending removal both carry is kept on its own, whatever happens to the block after it. A move
whose text the right document edits, and removals in a few places, are still accepted (see "only the shared
ones are kept" in `docs/architecture/ir_diff_engine.md`). The `DocxCompare` front door does **not** enable it: the
oracle batch this was decoded from turned out to be Word *Combine* output, and the front door models Compare,
so it only pre-accepts — see the next section.

The Word behavior worth pinning here: **Reject All on such an output does NOT restore the left document.**
Rejecting a preserved foreign `w:del` RESTORES its deleted text (text the left side never showed), and
rejecting a preserved foreign `w:ins` removes text the accepted view carried. Word's Combine output behaves
identically under Reject All — the one-sided round trip (`accept ≡ right` holds, `reject ≠ left` where
foreign markup exists) is inherent to preserving input revisions, not a Docxodus defect. Do not "fix" it.

### Relevant code

- `Docxodus/DocxDiff.cs` — `DocxDiffSettings.PreAcceptInputRevisions` + the `PreAccept(...)` pre-pass wired into
  all seven entry points; `IrMarkupRenderer.Render` clones the output on the LEFT package (the carry-over source);
  `DocxDiffSettings.PreserveInputRevisions` (the Word-Combine opt-in, precedence over the pre-accept).
- `Docxodus/Ir/IrReader.cs` — `ApplyRevisionView` (rule N13: `RevisionView.Accept` before IR build).
- `Docxodus/Ir/Diff/IrMarkupRenderer.cs` — `BuildPreservedOriginalIndex` / `NormalizePreservedClone` + the
  preserve-aware `EmitVerbatim`/`EmitWholeBlock`/`MarkWholeParagraph`/`MarkParagraphMark`/`MarkWholeTable`.
- `Docxodus/DocxDiffCompatibility.cs` — the `revisionsInInput` catalog entry (now `Covered`).

### Tests

`Docxodus.Tests/Ir/Diff/RevisionsInInputDefaultTests.cs` (pins the default: clean body + leaking carry-over +
the broken header round-trip), `PreAcceptInputRevisionsTests.cs` (the flag is the wrapper, no stale
authorship, every-scope round-trip, schema validity, multi-author redline-of-a-redline), and
`DocxDiffPreserveInputRevisionsTests.cs` (preservation of foreign ins/del in equal + inserted blocks, no
same-kind nesting, the fully-deleted-paragraph ride-along, the pinned reject caveat, precedence).

---

## `DocxCompare`: the original document's own pending changes

**Status:** Documented (2026-09) — a deliberate difference from Word (issue #845).

### The corner case

When the **original** document already carries tracked changes by another author, Word's Compare keeps
that document's pending insertions marked as insertions in its result, so accept-all on Word's redline gives
the revised text *plus* those retained insertions. The `DocxCompare` front door (every transport's compare)
does not: it compares the **accepted view** of each document (`PreAcceptInputRevisions`), so an original's
pending change is resolved as accepted before the diff, nothing by the earlier author survives, and only the
differences between the two accepted views are marked, by the compare author.

### Minimal XML reproducer

```xml
<!-- original.docx: Alice's insertion is still pending -->
<w:p>
  <w:r><w:t xml:space="preserve">The quick </w:t></w:r>
  <w:ins w:id="1" w:author="Alice" w:date="2026-01-01T00:00:00Z"><w:r><w:t xml:space="preserve">brown </w:t></w:r></w:ins>
  <w:r><w:t>fox.</w:t></w:r>
</w:p>
<!-- revised.docx: <w:p><w:r><w:t>The quick fox.</w:t></w:r></w:p>  (Alice's insertion rejected) -->
```

### Behavior table (Docxodus, measured; `[+x]` inserted, `[-x]` deleted, both by the compare author)

| Original | Revised | Docxodus redline | accept all | reject all |
|---|---|---|---|---|
| `quick [+Alice: brown] fox` | `quick brown fox` (accepted) | `quick brown fox` | `quick brown fox` | `quick brown fox` |
| `quick [+Alice: brown] fox` | `quick fox` (rejected) | `quick [-brown] fox` | `quick fox` | `quick brown fox` |
| `quick [+Alice: brown] fox` | `quick brown fox jumps` | `quick brown fox[+ jumps]` | `… fox jumps` | `quick brown fox` |
| `quick [+Alice: brown] fox` | same pending insertion | `quick brown fox` | `quick brown fox` | `quick brown fox` |
| `The [-Alice: lazy] dog` | `The dog` (accepted) | `The dog` | `The dog` | `The dog` |
| `The [-Alice: lazy] dog` | `The lazy dog` (rejected) | `The [+lazy] dog` | `The lazy dog` | `The dog` |

Word, per the issue's observation of its compare output: the original's pending insertion `brown` stays a
tracked insertion in the redline, so in the "rejected" row Word's accept-all gives `quick brown fox`, not the
revised document's `quick fox`. (Docxodus cannot run Word; the Word column is the reported behavior, not a
measurement made here.)

**Identical inputs follow the same policy (issue #1894).** Comparing a document with an exact copy of itself
returns its accepted view, so the earlier author's pending changes are resolved just as they are when the two
documents differ by one word. Before the fix, `DocxCompare`'s exact no-op shortcut returned the input
unchanged, pending changes and all: whether they survived a comparison depended on whether the other input
differed by a byte, and the `redline` CLI counted them as revisions it had found. The shortcut now applies only
when the input has nothing for the accept to resolve. A document without pending changes still comes back byte
for byte, and so does one with them when `PreserveInputRevisions` turns the accept off.

### Analysis — why the difference is deliberate

Every Docxodus comparison surface promises one contract: **accept all ≡ the revised document, reject all ≡
the original** (each as accepted). The redline reversibility proof, the delivery bundle's change receipt and
the semantic change set all rest on it. Retaining the original's pending insertions breaks both halves in the
"rejected" rows: accept-all keeps text the revised document removed, and reject-all removes text both
documents' accepted views contain. A redline that cannot be reversed to either input is the wrong default for
a comparison API, so the front door keeps resolving input revisions as accepted. A caller who needs the inputs'
own revisions carried through can set `PreserveInputRevisions`, which wins over the pre-accept, on the API or with
the `redline` CLI's `--preserve-input-revisions` (it preserves the *revised* document's pending changes within
the limits the section above describes, including its one-sided round trip). Without it the CLI notes on stderr
how many of each input's pending changes were accepted (issue #1895). Reproducing
Word's exact retention as an opt-in profile is possible later if a caller needs Word's accept-all semantics.

N-way consolidation follows the same policy (issue #1020). `DocxCompare.Consolidate`, and every
transport's consolidate op through it, accepts the base and every reviewer copy first. Word's Combine
would instead keep the inputs' revisions, but the consolidate renderer cannot carry them through: before
this policy the engine merged the accepted body while copying unchanged headers, footers and notes from the
base verbatim, so their pending markup leaked into the redline under its original author and rejecting all
changes no longer reproduced either the base or its accepted view in those parts.

### Relevant code

- `Docxodus/DocxCompare.cs` — `ApplyFrontDoorRevisionPolicy` (pre-accept only) and its N-way counterpart
  `ApplyFrontDoorConsolidatePolicy`, which `Consolidate` and `Internal/DocxDiffOps.cs` apply.
  `ExactNoOpResult` / `CanReturnExactNoOp` take the identical-input shortcut only when that policy has
  nothing to accept, which `RevisionProcessor.HasRevisionsToAccept` answers for every part the accept walks.
- `Docxodus/DocxDiff.cs` — `PreAcceptInputRevisions`, `PreserveInputRevisions`.

### Tests

`Docxodus.Tests/DocxCompareOriginalPendingRevisionsTests.cs` pins every row above through the front door
(redline markup, accept-all, reject-all, and that no change by the earlier author survives);
`DocxCompareTests.FrontDoorPolicy_*` pin the policy flags themselves, and `DocxCompareTests.ByteIdentical*`
the identical-input cases (body, header and note changes, a style change alone, a strict package, and the
`PreserveInputRevisions` clone). `McpCompareFrontDoorTests` pins them through the transports' front doors.
`ConsolidateFrontDoorTests` pins the N-way policy through `DocxCompare.Consolidate`, the facade, the
stdio host and the MCP consolidate form.

---

## Consolidate: two reviewers editing different words of one quantity (#1843)

### The corner case

Consolidation finds conflicts on base tokens. If one reviewer changes the first word of a quantity
and another adds words after it, the two edits touch different tokens. Both are kept, and accepting
everything gives a quantity neither reviewer wrote. The desktop word processor's own document-combining
feature does the same.

### Minimal reproducer

Single-paragraph documents, one plain run each:

```text
base        Crates hold six dozen samples.
Reviewer A  Crates hold nine dozen samples.
Reviewer B  Crates hold six dozen extra samples.
```

### Behavior table

The desktop word processor (build 16.0.20326) combined the copies in both reviewer orders and two ways:
the base with one copy and then the result with the other, and each copy's own comparison
against the base combined with the other's. Each way gave the same revisions and accepted text.

| Case | Docxodus, every policy (default word boundaries) | Docxodus, `wordSeparators: ".;!?"` | Desktop word processor (build 16.0.20326) |
| --- | --- | --- | --- |
| A: six → nine; B: adds "extra" | no conflict; accepted "nine dozen extra" | conflict; base wins: "six dozen" | no conflict marker; accepted "nine dozen extra" |
| A: one hundred → one hundred and twenty; B: one → three | no conflict; "three hundred and twenty" | conflict; base wins | no conflict marker; "three hundred and twenty" |
| Both replace "six" ("nine", "ten") | one conflict; `BaseWins` "six", `FirstReviewerWins` the first reviewer's word, `StackAll` both words in reviewer order | conflict | both insertions kept, the later-combined reviewer's word first ("tennine" with A combined first), one deletion, no conflict marker |
| Edits in different sentences of one paragraph | no conflict; both kept | no conflict; both kept | both kept |

LibreOffice Writer was not available on the capture machine.

### Analysis

On disjoint edits, the default matches the reference application, so it stays. A caller who needs a
plain-text quantity reviewed as a whole can widen the token with a punctuation-only separator set, as
`python/README.md` shows, and then gets a conflict that the reference application never reports.
On an overlapping replacement, Docxodus is stricter on purpose: it records the conflict and
applies the chosen policy. `StackAll` comes closest to the reference application, writing both
words in reviewer order rather than putting the later-combined reviewer's word first.

### Relevant code and tests

- `Docxodus/DocxDiffConsolidate.cs` — `ConflictResolution`.
- `Docxodus.Tests/DocxDiffOpsConsolidateTests.cs` —
  `Word_boundaries_determine_whether_two_edits_compete` pins the first row through the JSON facade.

---

## `*PrChange` inners are CT_*Base: rejecting a property change must NOT drop what lives outside it

**Discovered:** 2026-07-03, block-format-change family.

Word's block-level property-revision markers store the OLD properties in an inner element whose type is the `…Base` variant of the container — which **excludes** the sibling content that is not part of the tracked property change:

- `w:pPrChange`'s inner `w:pPr` is `CT_PPrBase` — no paragraph-mark `w:rPr`, and **no inline `w:sectPr`**.
- `w:sectPrChange`'s inner `w:sectPr` is `CT_SectPrBase` — **no `w:headerReference`/`w:footerReference`**.

### The trap

A naive reject implementation replaces the whole container with the inner:

```
// WRONG — drops the references / inline sectPr that were never part of the change
if (element.Name == W.sectPr && element.Element(W.sectPrChange) != null)
    return element.Element(W.sectPrChange).Element(W.sectPr);
```

Because the inner is reference-less, rejecting a `w:sectPrChange` deletes the section's headers and footers; rejecting a `w:pPrChange` on a section-final paragraph deletes the section break. This is a **silent** structural loss — the document still validates.

### Word's behavior

Word rejects the tracked *property* change (restores the old page setup / paragraph properties) while **keeping** the references and the inline `w:sectPr` intact — they were never revised.

| Reject a `w:sectPrChange` (section had a `w:headerReference`) | Header reference after reject |
|---|---|
| Word | preserved |
| Docxodus (before fix) | **dropped** |
| Docxodus (after fix) | preserved |

### The fix

`RevisionProcessor.RejectRevisionsForPartTransform` rebuilds the container: keep the CURRENT out-of-scope children (references for sectPr; the mark `w:rPr` + inline `w:sectPr` for pPr), restore the inner's in-scope properties.

### Relevant code

- `Docxodus/RevisionProcessor.cs` — the `w:sectPr`/`w:sectPrChange` and `w:pPr`/`w:pPrChange` reject branches.
- `Docxodus/Ir/Diff/IrMarkupRenderer.cs` — `ApplySectPrChange`/`ApplyBlockFormatChanges` produce the markers with reference-less CT_*Base inners (so they round-trip only *with* the fix).

### Tests

`Docxodus.Tests/Ir/Diff/BlockFormatChangeTests.cs` — `RejectRevisions_preserves_inline_sectPr_when_rejecting_a_pPrChange` and `SectPrChange_reject_preserves_header_footer_references`.

---

## Document metadata: `w:sectPr` in tables is a section break; `w:sectPr` in a text box is NOT

**Status:** Fixed (issue #51)

### Symptom

`WmlToHtmlConverter.GetDocumentMetadata()` reported the wrong number of sections
for documents whose section break lived inside a table cell — it only scanned the
body's direct children, so an in-cell `w:sectPr` was invisible and the section
count (and the per-section page dimensions / paragraph & table index ranges used
for lazy-loading pagination) were off.

### The corner case

A section break is expressed as a `w:sectPr` in the `w:pPr` of the paragraph that
*ends* the section (or the trailing `w:body/w:sectPr` for the final section).
While Word's UI does not let you place one inside a table, the OOXML is free to
carry a `w:sectPr` on a paragraph nested in a table cell, and a faithful metadata
scan must find it:

```xml
<w:body>
  <w:tbl>
    <w:tr><w:tc>
      <w:p><w:pPr>
        <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>   <!-- ends section 1 -->
      </w:pPr></w:p>
    </w:tc></w:tr>
  </w:tbl>
  <w:p><w:r><w:t>section 2</w:t></w:r></w:p>
  <w:sectPr><w:pgSz w:w="15840" w:h="12240"/></w:sectPr>          <!-- final section -->
</w:body>
```

The subtlety is what to do with a `w:sectPr` inside a **text box**. A text box
(`w:txbxContent`, reached through `w:r/w:pict/v:textbox` or the DrawingML
`wps:txbx`) is a **separate story**: it is floating content that does not
paginate the main document. A `w:sectPr` there is meaningless to main-document
pagination, and counting it would invent a phantom section and corrupt the page
dimensions reported for the surrounding content. The same is true of any story
reached only *through a run* — it must be excluded.

| Placement | Counts as a main-document section? |
|-----------|-----------------------------------|
| `w:body/w:p/w:pPr/w:sectPr` (body paragraph) | ✅ yes |
| `w:body/w:sectPr` (trailing) | ✅ yes |
| `w:tbl/w:tr/w:tc/w:p/w:pPr/w:sectPr` (table cell) | ✅ yes (this fix) |
| `…/w:txbxContent/w:p/w:pPr/w:sectPr` (text box) | ❌ no — separate story |
| header / footer / footnote / endnote / comment part | ❌ no — separate part, not in the body tree |

### The fix

`CollectSectionData` walks the body as a single **main story** in document order,
descending into tables (`w:tbl → w:tr → w:tc`) because a table cell's content is
part of that story, but treating every `w:p` as a **leaf** — only its direct
`w:pPr/w:sectPr` is inspected, never its runs. Because a text box is always nested
inside a run, this one rule excludes text-box section properties (and text-box
paragraphs) automatically, with no special-casing of `w:txbxContent`. Only
body-level tables count toward the table total (a nested table is part of its
containing cell's content), preserving the pre-fix counts for the common case.

Headers, footers, footnotes, endnotes and comments live in their own parts and
are never in the body tree, so they are out of scope by construction.

### Relevant code

`Docxodus/WmlToHtmlConverter.cs` — `CollectSectionData` (the recursive
`WalkMainStory` local function).

### Tests

`Docxodus.Tests/DocumentMetadataTests.cs` —
`DM022_GetDocumentMetadata_DetectsSectionBreakInsideTableCell` (in-cell break is
counted, table attributed to the section it starts in) and
`DM023_GetDocumentMetadata_IgnoresSectionPropertiesInsideTextBox` (a text-box
`w:sectPr` does not create a section, and text-box paragraphs are not counted).

---

## Tables: Word's compare backfills a hairline cell-margin/indent on fixed-width tables

**Status:** Fixed (DocxDiff — `WordCompareTableNormalizer`)

### Symptom

A DocxDiff redline of two documents containing a fixed-width table rendered (in LibreOffice) with every
cell's text shifted horizontally versus Microsoft Word's redline of the same pair — the whole table
"ghosts" against the oracle, costing large amounts of pixel-diff energy even when the tracked-changes
word stream is byte-identical to Word's.

### The corner case

A fixed-width table (`w:tblW w:type="dxa"`, cell widths summing to the table width) authored with **no**
explicit `w:tblCellMar` relies on the application's default cell margin. Word's and LibreOffice's defaults
disagree: LibreOffice insets cell text by ≈108 twips (its default), which on a fixed layout eats into the
declared column widths, while Word insets by a hairline.

Word's **compare** output does not leave the margin implicit — it materializes it. Across the Word-compare
corpus, every fixed-width table lacking cell margins came back with `w:tblCellMar` left/right **and** a
matching `w:tblInd` whose value equals the table's border width:

| Source `tblBorders` `w:sz` | Point size | Materialized `tblCellMar`/`tblInd` (twips) |
|---|---|---|
| `4` | 0.5 pt | `10` |

(`w:sz` is in eighths of a point; 1 pt = 20 twips, so twips = `sz × 2.5`.) AUTO-width tables
(`type="auto"`) are **not** normalized (Word leaves them bare), and a table that already declares
`w:tblCellMar` is left untouched.

| Renderer | Fixed-width table, no `tblCellMar` |
|---|---|
| Word (compare output) | inserts `tblCellMar`/`tblInd` = border width (hairline) → cells fill the fixed columns |
| LibreOffice (our un-normalized output) | applies its own ≈108-twip default → cell text shifts right, table ghosts |
| Docxodus (after fix) | inserts border-width inset like Word → renders where Word's does |

### The fix

`WordCompareTableNormalizer.NormalizeAll` runs as a single-owner post-pass over the assembled body blocks
in `IrMarkupRenderer.Render`. For each `w:tbl` whose `w:tblW` is `dxa`, that has a derivable border width
and no declared `w:tblCellMar`, it inserts `w:tblCellMar` (left/right) and `w:tblInd` at the border-width
inset, in CT_TblPrBase schema order. This mirrors the docDefaults backfill (`WordStockDocDefaults`) — the
engine's job is to reproduce Word's compare output, so its tables must land where Word's do. The inset is
a table property, not tracked-changes markup, so the `accept ≡ right` / `reject ≡ left` contract (verified
at body-text level) is unaffected.

**Known limitation:** on a pathological "repaired" document whose oracle itself normalized only *some* of
its tables, the rule over-fires on the un-normalized ones (no principled source condition distinguishes
them). The affected document is a deep residual on other grounds; the net effect across the corpus is a
strong improvement with no table rendered worse than the un-normalized default.

### Relevant code

- `Docxodus/Ir/Diff/WordCompareTableNormalizer.cs` — the normalization rule.
- `Docxodus/Ir/Diff/IrMarkupRenderer.cs` — `Render` invokes the post-pass after block assembly.

### Tests

`Docxodus.Tests/DocxDiffTableCellMarginBackfillTests.cs` — border-width backfill, border-width tracking
(`sz="8"` → 20), auto-width untouched, existing-margin untouched, no-border untouched.

---

## Tracked changes: author-color leak when input revisions are preserved

**Status:** Fixed (DocxDiff — `DocxDiffSettings.NormalizeRevisionAuthors`, opt-in)

### Symptom

A DocxDiff redline of a document whose source (the revised side) already carried tracked changes —
e.g. Google-Docs "suggestions" authored by *Online User*, or another reviewer's edits — rendered (in
LibreOffice) with that preserved content in a DIFFERENT COLOR from the fresh compare markup, while
Microsoft Word's oracle redline of the same pair was a single color. On a page dominated by such
content this cost large amounts of pixel-diff energy even though the tracked-changes markup was
structurally faithful.

### The corner case

LibreOffice colors tracked changes **by author**: each distinct `w:author` gets its own color. With
`PreserveInputRevisions` on (an opt-in on the raw `DocxDiff` API; the `DocxCompare` front door leaves it
off), the inputs' own revisions
ride through into the output under their **original** author, and the fresh compare revisions use the
engine's own author — so the output carries **two** authors and renders in **two** colors. Word's
compare output, for these documents, is single-author (its oracle carries one `w:author`), hence one
color.

Empirically across the corpus this is common but not universal — of 42 documents where our output
leaked a second author, 29 had single-author oracles (Word collapsed to one) and 13 had genuinely
multi-author oracles (Word kept more than one). Because there is no reliable structural signal that
distinguishes "Word collapsed" from "Word kept" on the input alone, this is exposed as an **opt-in
setting**, not default behavior.

| Renderer | Source with a preserved foreign-author revision |
|---|---|
| Word (compare output, these docs) | single `w:author` → one color |
| Docxodus (`PreserveInputRevisions` on) | fresh author + preserved author → two colors |
| Docxodus (`NormalizeRevisionAuthors` on) | all revision authors collapsed to one → one color |

### The fix

`IrMarkupRenderer.NormalizeRevisionAuthors` runs as a byte→byte post-pass over the rendered document
when the flag is set: it stamps `settings.AuthorForRevisions` onto the `w:author` of every
tracked-revision element (`w:ins`/`w:del`/`w:moveFrom`/`w:moveTo` and the `*Change` markers) across the
wordprocessing story parts (document, headers, footers, footnotes, endnotes, comments-part revisions),
leaving `w:comment` authors untouched (a comment is not a tracked change) and non-wordprocessing parts
(charts, customXml, SmartArt) alone. Author is presentation metadata, so revision structure — and the
`accept ≡ right` / `reject ≡ left` contract — is unaffected.

This normalizes the **render**, not the markup semantics — it matches how an author-coloring renderer
displays Word's single-author output, and it is a net-positive approximation (correct for the 29
single-oracle docs, a no-op-or-neutral change for the 13 multi-oracle docs in practice) enabled via an
explicit setting. It deliberately does not touch Consolidate/N-way output, whose per-reviewer authors
are intentional.

### Relevant code

- `Docxodus/Ir/Diff/IrMarkupRenderer.cs` — `NormalizeRevisionAuthors` / `RevisionBearingParts`.
- `Docxodus/Ir/Diff/IrDiffSettings.cs`, `Docxodus/DocxDiff.cs` — the flag + public mirror.

### Tests

`Docxodus.Tests/DocxDiffAuthorNormalizationTests.cs` — collapse of a preserved foreign author to the
single author; the leak when the flag is off.

---

## Tracked changes: the markup Word prints leaves the text's lines alone and replaces its colour

**Status:** Fixed (HTML render, `RevisionPresentation.Word`)

### The corner case

Two properties of a revised run read as if they still applied, and do not when Word prints All Markup:

- **The run's own colour.** Word draws inserted and deleted text in the author's colour and moved text in
  green, whatever `w:color` the run or its styles set. A deletion inside another author's insertion takes the
  colour of the deletion's author.
- **"This paragraph has no text."** A paragraph whose only text is `w:delText` is empty once the change is
  accepted, but while the deletion is shown it takes exactly the lines its struck text takes, with nothing
  after it. The same holds when the paragraph also carries a section break, which on an empty paragraph
  takes no line of its own.

```xml
<w:p>
  <w:del w:id="1" w:author="Alice"><w:r>
    <w:rPr><w:color w:val="0000FF"/></w:rPr><w:delText>Struck words.</w:delText>
  </w:r></w:del>
</w:p>
```

| Renderer | Colour of the words | Lines the paragraph takes |
|---|---|---|
| Word (All Markup) | the author's | those of the words |
| LibreOffice 24.2 (changes shown) | the author's | those of the words |
| Docxodus before | blue | those of the words and a trailing space, which can wrap |
| Docxodus | the author's | those of the words |

### Docxodus code

- `Docxodus/WmlToHtmlConverter.cs`: `TakesRevisionColor` drops the run's colour, so it inherits that of the
  innermost `ins` or `del`; `ParagraphHasInFlowContent` counts shown deleted text. The Docxodus presentation
  keeps both the run's colour and the placeholder, which the editor types into.

### Tests

`Docxodus.Tests/RevisionPresentationTests.cs`, `npm/tests/export-word-revision-layout.spec.ts`.

---

## Tracked changes: superseding pending text nests `w:ins > w:del`, and an author's own text just disappears

### Symptom

Two tracked whole-paragraph replacements in a row (author A, then author B) accepted to the
concatenation of both proposals (issue #786): the first replacement's `w:ins` was left live
beside the second one's `w:del` of the original text.

### What Word writes

When B deletes text that A inserted and nobody has accepted yet, Word does not remove A's
insertion and does not wrap it: it records B's deletion *inside* A's insertion, converting the
text to its deleted spelling:

```xml
<w:ins w:author="A"><w:del w:author="B"><w:r><w:delText>Hamburg</w:delText></w:r></w:del></w:ins>
<w:ins w:author="B"><w:r><w:t>Köln</w:t></w:r></w:ins>
```

Accepting everything keeps only `Köln`; rejecting everything restores the original; rejecting
only B's deletion brings `Hamburg` back as A's pending insertion. When B deletes text that **B**
inserted, Word writes nothing at all — the text simply disappears, envelope and all — because a
pending insertion its own author withdraws has no reviewable state left. The same holds for a
whole paragraph B inserted and then deleted: it is gone, not marked.

A deleted hyperlink keeps its shell and carries the deletion inside it (`w:hyperlink > w:del >
w:r`); an inserted one carries the insertion the same way. `CT_RunTrackChange` does not admit
`w:hyperlink` as a child, so `w:ins > w:hyperlink` fails schema validation.

| Engine | B replaces A's pending text | B replaces B's pending text |
|---|---|---|
| Word | `w:ins(A) > w:del(B)`; accept keeps only the latest | text removed outright |
| Docxodus before #786 | A's `w:ins` left live beside B's `w:del` of the original | same |
| Docxodus | matches Word | matches Word |

### Docxodus code

`DocxSession.DeleteInlineElementInPlace` is the single owner of the in-place deletion policy
(`ReplaceText`, `DeleteBlock`/`DeleteRange`/`DeleteSection`, content-control fills); the
stateless `RevisionProcessor` reverses `w:del` only under `w:p`, `w:hyperlink`, `w:fldSimple`,
`w:dir` and `w:bdo` (looking through `w:sdt`/`w:sdtContent`/`w:smartTag`), which is why
deletions are written per run inside their carriers and never as `w:del > w:sdt` or under
`w:customXml`.

## Office Math: revision wrappers nested inside `m:r` are invalid, and the engine preserves them

**Status:** Deliberate — not repaired (decided 2026-09-02, issue #642)

### The behavior

A small set of older Word documents place a tracked-revision wrapper (`w:ins`/`w:del`) *directly
inside* an Office Math run, as `m:r`'s child. The schema does not allow it: `m:r`'s content model
is `m:rPr?`, `w:rPr?`, then the text elements, and revision marking on a math run belongs inside
`w:rPr`. `OpenXmlValidator` reports exactly one finding per occurrence:

```text
[Schema] The element has invalid child element 'w:ins'.
  List of possible elements expected: <m:rPr>.
  path: /w:document[1]/w:body[1]/w:p[2]/m:oMathPara[1]/m:oMath[1]/m:r[2]
```

### Minimal reproducer

`TestFiles/WC/WC012-Math-After.docx` carries the shape verbatim:

```xml
<m:r>
  <w:ins w:id="0" w:author="Eric White" w:date="2016-04-21T19:17:00Z">
    <w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>
    <m:t>2</m:t>
  </w:ins>
</m:r>
```

### Consumer comparison

| Consumer | Result |
|---|---|
| `OpenXmlValidator` | 1 schema finding |
| LibreOffice 25.8 | loads and renders the document without complaint |
| `DocxDiff` (exact comparison, input revisions not accepted) | returns the input's bytes unchanged, finding included |
| `DocxCompare` | accepts the wrapper as a pending revision, as it accepts any other (issue #1894); the accepted view happens to be valid |
| `WmlComparer` (removed in v11.0.0) | emitted a repaired package — 0 findings, different bytes |

### The decision

**Docxodus preserves the shape rather than rewriting it.** Repairing it would mean silently
changing bytes a caller did not ask us to change, in a package that no consumer we can test is
actually choking on. `WmlComparer` did repair it, but only as a side effect of rebuilding the whole
document from its own model — the same whole-package reserialization that made it drop content
elsewhere (it also took this document's validator findings from 80 to 29 on unrelated markup). That
is not a property worth reconstructing deliberately.

The consequence is stated rather than implicit: an invalid input the engine passes through stays
invalid on the way out (the front door's accept resolves this one only because it is a pending
revision), and Docxodus is not a document-repair tool. A caller that needs the shape normalized should validate its
inputs before feeding them in. If a consumer is ever found that genuinely fails on this markup, the
right home for a repair is `StrictOoxmlNormalizer`, so every entry point benefits rather than only
comparison.

This also explains why `DocxCompare.CanReturnExactNoOp` no longer looks for this shape. Through v10
it deliberately refused the exact-clone shortcut for it, so the document would be routed through
the repairing legacy path instead. With no engine repairing it, that guard only bought a full
comparison that returned the same bytes and the same finding. The front door does still route this
document through the engine, for another reason: the wrapper is a pending revision, and the front
door compares every input as accepted (issue #1894). That is the revision policy, not a repair.

### Tests

`Docxodus.Tests/DocxCompareTests.cs` —
`ByteIdenticalMalformedMathRevision_PassesThroughTheEngineUnrepaired` pins the behavior: an exact
`DocxDiff` comparison returns the input's bytes, schema finding included, and the front door returns
the accepted view.

---

## Inline paragraph frames: wrapping determines flow height (#1487)

Two paragraphs with the same inline frame properties share one frame. The next ordinary
paragraph's placement depends on `w:wrap`, even though the frame uses `w:yAlign="inline"`:

```xml
<w:p><w:r><w:t>Before</w:t></w:r></w:p>
<w:p><w:pPr><w:framePr w:w="3600" w:x="240" w:hAnchor="text"
  w:vAnchor="text" w:yAlign="inline" w:wrap="around"/></w:pPr>
  <w:r><w:t>Frame first</w:t></w:r></w:p>
<w:p><w:pPr><w:framePr w:w="3600" w:x="240" w:hAnchor="text"
  w:vAnchor="text" w:yAlign="inline" w:wrap="around"/></w:pPr>
  <w:r><w:t>Frame last</w:t></w:r></w:p>
<w:p><w:r><w:t>After</w:t></w:r></w:p>
```

The original Sage probes use 12 pt exact lines and no paragraph before/after spacing. The
frame is 180 pt wide and offset 12 pt from the text edge. Native Word for the web substituted
Times New Roman for the requested Liberation Serif, so these captures establish behavior,
not font-matched raster parity.

| Placement | Word for the web | LibreOffice 25.8.7.3 | Docxodus before | Docxodus after |
|---|---|---|---|---|
| Body, inline `around` | After beside the first frame line, 192 pt from the text edge | Ignores inline frame positioning; four ordinary lines | After overprints the first frame line | After beside the frame |
| Body, inline `notBeside` | After below both frame lines | Ordinary paragraph flow | After overprints the first frame line | Frame height precedes After |
| Header/footer, inline `around` | Following story text wraps beside the frame; paint may extend past the normal story flow | Ordinary paragraph flow | Following text overprints frame text | Story wrapping and header-to-body exclusion retained |
| Inline frame in a table cell | Frame properties ignored; ordinary text edge and flow | Ordinary paragraph flow | Frame offsets and overlap retained | Ordinary paragraph flow |

With 52 preceding 12 pt lines on Letter paper with 72 pt margins, Word keeps the two-line
frame on page 1. `around` keeps After beside it; `notBeside` moves only After to page 2.
With 53 preceding lines the frame itself moves as a whole. Exact/minimum frame heights keep
their stored size, while `hRule="auto"` uses the text's natural height.

`CreateBorderDivs` in `WmlToHtmlConverter.cs` owns paragraph grouping and the flow/wrapping
contract. The paginator measures the resulting frame rectangles, shares their exclusions with
paragraph fragmentation and running stories, and promotes the frame text to the page without
losing source anchors. Exclusion segments end at each following frame anchor so later frames
cannot widen earlier tables' float boxes. A frame's required painted extent is separate from
ordinary flow height; a table's clearance below a frame is additive after margin collapse.

Four isolated native captures distinguish text distances. `hSpace="120"` adds 6 pt beside an
`around` frame without moving the frame or preceding paragraph; `notBeside` ignores it.
`vSpace="80"` leaves frame paint fixed but reflows preceding text: `around` puts Before beside
the frame, while `notBeside` moves Before below it and then lays out After. With a long preceding
paragraph, Word can move only its final line below the frame. Adding placeholder margins cannot
reproduce that behavior.
At a page edge, Word can move the frame to page 2 while leaving the preceding paragraph on page 1.
The previous diagnosed ordinary-flow fallback fit that probe on one page. The paginator now
expands the exclusion by the normalized vertical distance while keeping the painted anchor fixed.
It replays pristine source paragraphs against all admitted rectangles, measures the extra prefix
height on clones, and charges that height alongside frame extent and notes. Deferral discards the
speculative replay. Adjacent frames capture their anchors together; separated frames capture
theirs after the earlier frame has reflowed its prefix (#1510).

Native centered wrapping uses both sides of the same line. A 180 pt frame centered at x216 pt
leaves text at x72 pt and x396 pt on each of its first two lines. Right alignment puts the frame
at x360 pt and text on its left; a page-relative 12 pt offset puts the frame at x12 pt and text
at x192 pt. The paginator now subtracts full frame rectangles from each line and fills both
available intervals with legal source fragments. Measurement and final frame placement share
the horizontal anchor resolver. All source words and paragraph ownership survive fragmentation.

Seven original Sorrel benchmark inputs were exported through Word Online on October 31, 2026.
They reproduce those four placements and verify `notBeside`, `none` and ordinary-flow controls.
Word substituted Times New Roman for Liberation Serif, so these captures establish behavioral
regions rather than font-matched raster references. Their complete token inventories and layout
checks pass; font substitution remains explicitly ineligible for reference scoring.

Unsupported paragraph arrangements retain a warning and strict export refusal until their
line layout is implemented; positive vertical distance still uses diagnosed ordinary flow.
See [the capability boundary](architecture/docx_converter.md#paragraph-text-frames) and
[#1510](https://github.com/JSv4/Docxodus/issues/1510) for preceding-line vertical reflow.

## Text frames: a partial direct `w:framePr` combines with the style's

A paragraph style can define a text frame, and a paragraph that uses the style can carry its own
`w:framePr` with only some attributes. Here the paragraph sets only `w:wrap`:

```xml
<!-- styles.xml -->
<w:style w:type="paragraph" w:customStyle="1" w:styleId="StampFrame">
  <w:name w:val="Stamp Frame"/>
  <w:pPr><w:framePr w:w="8640" w:wrap="auto" w:vAnchor="text" w:hAnchor="page" w:x="1008" w:y="40"/></w:pPr>
</w:style>

<!-- footer1.xml -->
<w:p>
  <w:pPr><w:pStyle w:val="StampFrame"/><w:framePr w:wrap="auto"/></w:pPr>
  <w:r><w:t>REF 55-0912 rev3</w:t></w:r>
</w:p>
<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Leaf 4</w:t></w:r></w:p>
```

### Comparison

Letter page, 1in margins. The x column is where the stamp text begins.

| Paragraph's own `w:framePr` | LibreOffice 25.8.7.3 (PDF export) | Docxodus before | Docxodus after |
|---|---|---|---|
| none (style only) | x = 72.1pt: no frame, the paragraph stays in the footer's flow | frame at `left: 50.4pt`, 432pt wide, page-anchored | unchanged |
| `w:wrap="auto"` | x = 50.5pt: the style's `w:x` of 1008 twips | frame at `left: 0`, no width, text-anchored | frame at `left: 50.4pt`, 432pt wide, page-anchored |
| `w:wrap="auto" w:x="2000"` | x = 100.1pt: the paragraph's `w:x`, the style's other attributes | frame at `left: 100pt`, no width, text-anchored | frame at `left: 100pt`, 432pt wide, page-anchored |

Word was not tested.

### Analysis

LibreOffice resolves a direct `w:framePr` attribute by attribute: each attribute the paragraph sets
wins, and each it omits comes from the style. Docxodus already resolves `w:spacing` and `w:ind` that
way, but `w:framePr` was on no list of properties to merge attribute by attribute, so the
paragraph's element replaced the style's whole and the frame lost its width, its horizontal anchor
and its offsets.

LibreOffice also ignores a frame that only the style defines (first row). Docxodus renders that frame,
and this fix leaves that case alone.

### Two exceptions: alignment pairs and drop caps

A plain attribute-by-attribute merge is wrong in two places. Each probe below is a body paragraph
in a style `F`, on a Letter page with 1in margins, measured in a LibreOffice 25.8.7.3 PDF export.
The frame is 2880 twips (144pt) wide where the style sets `w:w`.

**`w:x`/`w:xAlign` and `w:y`/`w:yAlign` are one setting per axis.** Within one element, the
paginated view gives `w:xAlign` precedence over `w:x` and `w:yAlign` over `w:y`. A naive merge
combines a style's `w:xAlign` with the paragraph's own `w:x` into a pair neither layer wrote, so the
paragraph's offset is lost. LibreOffice keeps the offset the paragraph set:

| Style `w:framePr` | Paragraph `w:framePr` | LibreOffice frame text |
|---|---|---|
| `w:w="2880" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:xAlign="center" w:y="4000"` | `w:wrap="around" w:x="2000"` | x = 100.1pt (the paragraph's `w:x`, not centred) |
| same | restates every attribute, with `w:x="2000"` in place of `w:xAlign` | x = 100.1pt |
| `w:w="2880" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="2000" w:yAlign="center"` | `w:wrap="around" w:y="4000"` | y = 200pt (the paragraph's `w:y`, not centred) |
| `w:w="2880" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="2000" w:y="4000"` | `w:wrap="around" w:xAlign="right"` | x = 468pt (right-aligned on the page) |
| `w:w="2880" w:wrap="around" w:vAnchor="page" w:hAnchor="margin" w:x="2000" w:y="4000"` | `w:wrap="around" w:hAnchor="page" w:xAlign="center"` | x = 234pt (centred on the page) |

The anchors are separate settings, not part of their axis. A paragraph that sets only `w:hAnchor`
keeps the style's offset or alignment and measures it from its own anchor:

| Style `w:framePr` | Paragraph `w:framePr` | LibreOffice frame text |
|---|---|---|
| `w:w="2880" w:wrap="around" w:vAnchor="page" w:hAnchor="margin" w:xAlign="right" w:y="4000"` | `w:wrap="around" w:hAnchor="page"` | x = 468pt (right-aligned on the page) |
| `w:w="2880" w:wrap="around" w:vAnchor="page" w:hAnchor="page" w:x="2000" w:y="4000"` | `w:wrap="around" w:hAnchor="margin"` | x = 172.1pt (the style's 100pt from the margin) |
| `w:w="2880" w:wrap="around" w:vAnchor="margin" w:hAnchor="page" w:x="2000" w:y="2000"` | `w:wrap="around" w:vAnchor="page"` | y = 100pt (the style's 100pt from the page) |

**A style's `w:dropCap` never reaches a paragraph with its own `w:framePr`.** The style below
defines a three-line drop cap. Converting each probe to ODT shows whether LibreOffice built a drop
cap (`style:drop-cap`) or an ordinary frame (`draw:frame`):

| Style `w:framePr` | Paragraph `w:framePr` | LibreOffice |
|---|---|---|
| `w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"` | `w:wrap="around" w:hAnchor="page" w:x="4000" w:vAnchor="page" w:y="4000"` | ordinary frame at (200pt, 200pt) |
| same | `w:wrap="around"`; `w:w="2880"`; `w:hAnchor="page"`; `w:x="4000"`; or `w:vAnchor="page" w:y="4000"` | ordinary frame in each case |
| same | `w:lines="2"` | ordinary frame |
| `w:dropCap="drop" w:lines="3" w:wrap="around" w:hAnchor="page" w:x="4000" w:vAnchor="page" w:y="4000"` | `w:wrap="around"` | ordinary frame at (200pt, 200pt) |
| none | `w:dropCap="drop" w:lines="3" w:wrap="around" w:hAnchor="page" w:x="4000" w:vAnchor="page" w:y="4000"` | drop cap, positioning ignored |
| `w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"` | none | no frame and no drop cap (the style-only rule above) |

Docxodus treats a paragraph whose merged frame has a `w:dropCap` other than `none` as a drop cap and
renders no frame for it. The last row shows LibreOffice also ignores a drop cap that only the style
defines. Docxodus keeps treating that paragraph as a drop cap, as it did before this fix. Whether a
`w:dropCap` passes from a parent style to a `w:basedOn` style that has its own `w:framePr` cannot be
measured this way, because LibreOffice ignores style-only frames. Docxodus applies the same rule
there and does not inherit it. Word was not tested.

### Code involved

`FormattingAssembler.MergeStyleElement` merges each pair of property layers (style chain, table style,
numbering and direct formatting). `w:framePr` is now one of its special-cased children and goes through
`FramePrMerge`. When the higher-priority layer sets `w:x` or `w:xAlign`, it drops both from the lower
layer, and likewise for `w:y` and `w:yAlign`. It always drops `w:dropCap` and `w:lines`. It then hands
the rest to `AttributeMerge`, the same higher-priority-attributes-first merge `w:spacing` uses.
`WmlToHtmlConverter.CreateBorderDivs` reads the merged element.

### Tests

`Docxodus.Tests/FramePrStyleMergeTests.cs`.

---

## Headers/footers: a first/even part can outlive its `w:titlePg` / `w:evenAndOddHeaders` flag

### The behavior

A `w:headerReference`/`w:footerReference` of type `first` or `even` is **inert on its own**. Word
renders the first-page stories only when the governing `w:sectPr` carries `w:titlePg`, and the
even-page stories only when the settings part carries `w:evenAndOddHeaders`.

The trap is what Word does when the user turns those options back **off** in the UI ("Different
first page" / "Different odd & even pages"): it removes only the flag. The header/footer parts and
their references stay in the package. A document can therefore carry a complete set of six stories
— default/first/even for both header and footer — with neither flag set, which is exactly the shape
of `TestFiles/HC031-Complicated-Document.docx`.

### Minimal reproducer

```xml
<!-- word/document.xml — references present, no w:titlePg -->
<w:sectPr>
  <w:headerReference w:type="first"   r:id="rId15"/>
  <w:headerReference w:type="default" r:id="rId12"/>
  <!-- no <w:titlePg/> -->
</w:sectPr>
```

`word/header3.xml` (the `first` part) can hold arbitrary content and **no renderer will show it**.

### Renderer comparison

| Renderer | Result |
|---|---|
| Word | First-page header ignored; the Default header renders on page 1. |
| LibreOffice | Identical — verified by converting to PDF; the first/even content never appears. |
| Docxodus (`WmlToHtmlConverter`, pagination) | Same: `selectHeader`/`selectFooter` only pick the first/even story when the flags resolve. |

So all three agree. The hazard is not a rendering divergence — it is that **writing content into
such a story appears to succeed and silently produces an invisible result**.

### Why it bites a mutation API

`DocxSession.SetHeaderText`/`SetFooterText` set the flags as a side effect of writing content, so
authoring a story from scratch is fine. But a caller that *edits an existing* first/even story —
via `ReplaceText`/`ApplyFormat` on the story's paragraph anchor, which is what an anchor-addressed
editor does — never goes through that path, and the flag is never added. The saved file then
contains the user's text in the right part, rendered nowhere.

### Relevant code

- `Docxodus/DocxSession.cs` — `EnsureHeaderFooterVisible` (the section-level operation that sets
  the flags independently of a content write); `SetHeaderFooterText` (the create-time path).
- `Docxodus/WordprocessingMLUtil.cs` — `EnsureEvenAndOddHeaders` (inserts the settings child at its
  CT_Settings schema slot; see the settings-ordering note above).
- `npm/src/editor-headerfooter.ts` — the editor band calls the op whenever `first`/`even` is
  selected, because selecting that kind *is* the user asking for a different first/even page.

### The second-order surprise (worth surfacing in a UI)

Turning either flag on means those pages stop inheriting the Default stories **entirely**, and
`w:evenAndOddHeaders` is document-global and governs footers as well as headers. A section with a
populated Default footer but an empty even footer therefore shows *no footer at all* on even
pages, and enabling `w:titlePg` with an empty first-page footer leaves page 1 without one. This is
spec-correct and reproduces identically in Word and LibreOffice; the editor's header/footer bands
show an inline note for both cases.

### The render side of the same rule

The flag governs **reading** too, and our paginated renderer originally got it wrong in the
opposite direction: `RenderPaginatedHeaderFooterRegistry` gated the *first* stories on
`w:titlePg` but emitted the *even* stories whenever a `w:type="even"` reference existed, with no
check on `w:evenAndOddHeaders`.

| Renderer | Even-page footer, reference present, `w:evenAndOddHeaders` absent |
|----------|------------------------------------------------------------------|
| Word | Default story |
| LibreOffice 25.8 | Default story |
| Docxodus (before) | **Even story** |
| Docxodus (after) | Default story |

Found by smoke-testing the NVCA model certificate of incorporation
(`https://nvca.org/wp-content/uploads/2025/10/NVCA-Model-COI-10-1-2025.docx`), a real filing
template that carries three `w:type="even"` footer references with the flag absent. Its leftover
even footer reads `DRAFT` and carries no `PAGE` field, so the paginated view showed `DRAFT` — and
therefore no page number at all — on every even page, where LibreOffice showed
`Last Updated October 2025` and the roman-numeral page number.

The fix mirrors the existing `hasTitlePage` gate with a `hasEvenAndOddHeaders` one, so both stories
are governed by their own flag in the same place.

### Tests

`Docxodus.Tests/DocxSessionTests.cs` — `DS268` (flags set for pre-existing stories, idempotent,
lands in the section that carries the reference rather than merely the trailing `sectPr`);
`Docxodus.Tests/PaginatedHeaderFooterGatingTests.cs` — `PHF001`/`PHF002` (even stories follow
`w:evenAndOddHeaders`) and `PHF003` (first stories follow `w:titlePg`, pinned so the two rules
cannot drift apart); `npm/tests/editor-headerfooter.spec.ts` — the end-to-end assertion over the
saved package.

---

## Endnotes: the default `w:numFmt` is lowerRoman, not decimal

### The behavior

Footnote and endnote markers do **not** share a default numbering format. With no `w:numFmt`
declared anywhere — no `w:footnotePr`/`w:endnotePr` in the settings part, none in any `w:sectPr` —
Word and LibreOffice number footnotes `1, 2, 3…` but endnotes `i, ii, iii…` (lowercase roman).
ECMA-376 pins this: `w:numFmt`'s default is `decimal` in a footnote context (§17.11.17/§17.11.18)
but `lowerRoman` in an endnote context (§17.11.17/§17.11.19). A typical Word-authored package
carries a `w:endnotePr` in settings.xml that declares only the two reserved separator notes and
**no** `w:numFmt` at all, so the spec default is what actually renders.

Precedence when the format IS declared: a `w:numFmt` inside a section's `w:sectPr/w:endnotePr`
overrides the document-wide declaration in settings.xml for that section.

### Minimal reproducer

```xml
<!-- word/settings.xml — Word's usual shape: endnotePr present, numFmt absent -->
<w:endnotePr>
  <w:endnote w:id="-1"/>
  <w:endnote w:id="0"/>
</w:endnotePr>
```

Cite one endnote from the body (`TestFiles/WC/WC036-Endnote-With-Table-Before.docx` is exactly
this shape).

### Renderer comparison

| Renderer | Endnote marker | Footnote marker |
|----------|----------------|-----------------|
| Word | `i` | `1` |
| LibreOffice | `i` | `1` |
| Docxodus (before fix) | `1` | `1` |
| Docxodus (issue #414 fix) | `i` | `1` |

### Relevant code

`WmlToHtmlConverter.GetNoteNumberFormat` resolves the effective token (sectPr-level `notePr` →
settings-part `notePr` → spec default), `FormatNoteNumber` renders the glyph via
`ListItemTextGetter_Default.GetListItemText`, and the footnotes/endnotes section `<ol>` carries
the matching CSS `list-style-type` (`NoteListStyleType`).

### Pagination must preserve an endnote paragraph's computed font

The `notes-endnote` benchmark inherits this paragraph formatting from its defaults:

```xml
<w:docDefaults>
  <w:rPrDefault><w:rPr><w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
  <w:pPrDefault><w:pPr><w:spacing w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>
</w:docDefaults>
```

Flattening `section.endnotes > ol > li > p` lets a long note continue across pages.
Its paragraph can get its font from a CSS class or a list ancestor, so an empty
inline `style.fontSize` does not mean the section's font applies. Copy the attached
paragraph's computed presentation before detaching it, using the same helper as
promoted drawings. Substituting the section's 12 pt font for an 11 pt paragraph
also disables natural-line baseline correction: the original `notes-endnote`
benchmark moved its text upward by 0.75 pt while leaving its marker unchanged.
Preserving the paragraph font restores its historical baseline and retains
automatic-spacing fragmentation. Browser tests compare glyph placement with an
equivalent body paragraph and verify every word of a continued note.

| Renderer | `NoteText` top, pt |
|---|---:|
| LibreOffice 25.8.7.3 | 165.899 |
| Historical Docxodus | 165.702203 |
| Docxodus before repair | 164.952203 |
| Docxodus after repair | 165.702203 |
| Word | No fresh capture for this case |

## Layout: Word's line breaking and table sizing have no matching CSS default

### The behavior

Two of Word's layout invariants are the OPPOSITE of what CSS does by default, so an HTML
rendering of a DOCX gets them wrong unless the converter says otherwise.

1. **A word wider than its column is broken, not overflowed.** Word and LibreOffice put as much
   of an over-long word on the line as fits and break the rest. CSS's initial
   `overflow-wrap: normal` never breaks inside a word, so it runs past the margin instead.

2. **A table never exceeds the text column.** Word's table layout — fixed or AutoFit — keeps the
   table inside the column, narrowing columns when it must. CSS's `table-layout: auto` does the
   reverse: a cell's widest unbreakable word is a min-content floor, and the table is GROWN until
   that floor is satisfied, container be damned. A table box is not shrinkable below it.

The two compound. Enlarging a run inside a fixed-width cell raises the cell's min-content, which
widens the table, which overflows the page — the visible symptom being document text painted
outside the sheet and clipped by the window.

### Minimal reproducer

```xml
<w:tbl>
  <w:tblPr>
    <w:tblW w:w="9936" w:type="dxa"/>   <!-- 496.8pt: a full-width US Letter table -->
  </w:tblPr>
  <w:tblGrid><w:gridCol w:w="9936"/></w:tblGrid>
  <w:tr><w:tc><w:p><w:r>
    <w:rPr><w:sz w:val="132"/></w:rPr>   <!-- 66pt -->
    <w:t>Edit this document.</w:t>
  </w:r></w:p></w:tc></w:tr>
</w:tbl>
```

Rendered into a 354pt-wide container (a phone):

| Renderer | Result |
|----------|--------|
| Word | Table at the text column width; "document." breaks or wraps inside it |
| LibreOffice | Same; the page is zoomed to fit the window, never reflowed narrower |
| Docxodus (before) | `<table>` grown to ~462pt by the cell's min-content; text clipped by the window |
| Docxodus (after) | Table at the column width, word wrapped, page zoomed to fit |

### Analysis

CSS has no single property for "lay out like a word processor". The behaviors have to be
assembled:

- `overflow-wrap: break-word` gives Word's line breaking, but deliberately does NOT change
  intrinsic sizing — which is why it alone does not stop the table from growing. (Chrome's UA
  stylesheet sets it on `[contenteditable]`, which is why an editable paragraph appears to break
  correctly while the table around it still overflows.)
- `overflow-wrap: anywhere` DOES lower min-content, so it is the right rule for table cells.
- `table-layout: fixed` (with the column widths in a `colgroup`) is the analogue of Word's
  `w:tblLayout` fixed: authored widths become binding and content wraps inside them.
- `max-width: 100%` enforces "a table never exceeds the text column" for the AutoFit case.

None of it helps if the container is the wrong width to begin with: the text column must come
from `w:sectPr`, and a window narrower than the page must ZOOM, the way every word processor
does, rather than reflow.

### Relevant code

`Docxodus/WmlToHtmlConverter.cs` — `GenerateDocumentLayoutCss` (always emitted, ahead of the
caller's `GeneralCss` so a consumer can still override), `IsFixedLayoutTable`/`CreateColGroup`
(`ProcessTable`), and `CreateSectionDivs`, which stamps section geometry in every render mode
rather than only under `PaginationMode.Paginated`. `npm/src/page-geometry.ts` reads that geometry;
`npm/src/viewport.ts` (`DocumentViewport`) applies the column width and the fit-to-width zoom.

### Tests

`Docxodus.Tests/HtmlConverterTests.cs` — `HC056` (layout CSS always emitted), `HC057` (section
geometry outside Paginated mode), `HC058`/`HC059` (fixed vs AutoFit table layout);
`npm/tests/editor-page-geometry.spec.ts` — the end-to-end assertion that a 66pt heading on a
390px viewport leaves nothing overflowing the sheet.

---

## Package Output

### Misleading Deflate Hints Cause Compression Loss

**Status:** Fixed (August 2026)<br>
**Issue:** #331<br>
**Test:** `Docxodus.Tests/PackageCompressionTests.cs` (PKG331–PKG334)

#### The problem

Word-authored OPC packages commonly set bits 1–2 of each ZIP entry's general-purpose flag to the
"superfast" deflate hint, even when the existing compressed bytes have a high compression ratio.
That hint is not evidence of how efficiently the current bytes were actually compressed.

.NET 10's `ZipArchive` update-mode constructor maps those bits back to a compression policy for a
future rewrite: normal → `Optimal`, maximum → `SmallestSize`, and both fast/superfast → `Fastest`.
`System.IO.Packaging` preserves unchanged entries efficiently, but an XML part opened for writing
inherits the source entry's policy. A normal Open XML save can therefore keep every unchanged
binary part intact while recompressing changed XML with `Fastest`.

On `HC031-Complicated-Document.docx`, a representative 25-part fixture, the pre-fix session save
showed the characteristic disproportion:

| Scope | Before save | Pre-fix output | Uncompressed change |
|---|---:|---:|---:|
| `word/document.xml` compressed bytes | 19,290 | 24,219 | +742 |
| Whole package bytes | 42,336 | 51,491 | about +800 total |

The package grew by 9 KB even though the actual XML grew by less than 1 KB. Recompressing the exact
same output payloads with an explicit policy produced 37,101 bytes at `Optimal` and 36,724 bytes at
`SmallestSize`, isolating compression selection as the cause.

#### Output policy

`ZipPackageOutputNormalizer` runs only after the owning `Package`/`OpenXmlPackage` has finished
writing an output. Byte-exact clone and no-op comparison paths return the cloned package directly,
so they neither change ZIP representation nor pay the finalization cost. For modified output, the
normalizer builds a fresh archive in one streaming pass and:

1. copies every entry payload without parsing or reserializing it, preserving content types,
   relationship parts, signature parts, macros, and all other OPC semantics;
2. preserves entries as stored when their completed source representation got no benefit from
   compression (the normal case for JPEG/PNG and similar media);
3. uses `CompressionLevel.Optimal` for frequently written package markup, balancing size and save
   latency, and `SmallestSize` for compressible binary assets such as embedded fonts;
4. preserves entry names, order, timestamps, comments, and existing external attributes; and
5. assigns sane Unix permissions to zero-attribute entries, subsuming the issue #302 output pass
   so the archive is rewritten only once.

This is deliberately an output-boundary policy, not a byte-header patch or reflection workaround.
Changing ZIP flags on a live package would put its archive bookkeeping out of sync, while setting
`OpenXmlPackage.CompressionOption` controls only newly created parts and cannot repair existing
parts rewritten in update mode.

#### Performance tradeoff

Finalization performs one sequential inflate/copy/deflate pass and holds the source and destination
archives in memory. That costs more CPU than returning the update-mode ZIP directly, but the
latency-sensitive XML path uses `Optimal`, stored media avoids compression work, and the pass
replaces the previous separate Unix-metadata rewrite. The cost is bounded to final output
production; editing, projection, undo, and intermediate operations are unchanged. This policy
favors storage and transfer efficiency for batch-produced documents without paying maximum
compression cost on every XML save.

### Content cloned into another part loses its namespace declarations

**Status:** Fixed<br>
**Issue:** #836<br>
**Tests:** `Docxodus.Tests/DocxDiffImportedNamespaceTests.cs`, `Docxodus.Tests/PartNamespacesTests.cs`

#### The problem

Word declares every namespace a part uses on the part's root element and lists its extension
prefixes in the root's `mc:Ignorable`. A comparison copies content from the revised document into
parts that came from the original: list definitions into `numbering.xml`, styles into
`styles.xml`, paragraphs into `document.xml`, notes and comments into their parts. Copying uses
LINQ to XML clones, which keep each element's and attribute's namespace but not the declarations
on the ancestors they were cloned from. When the original's part root declares only `w:` (common
for documents produced by a generator rather than by Word), the output part contains names and
prefix lists that nothing in scope declares:

```xml
<!-- original numbering.xml declares only w:; the list definition is copied from a Word document -->
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="1" p3:restartNumberingAfterBreak="0"
                 xmlns:p3="http://schemas.microsoft.com/office/word/2012/wordml">
    <w:lvl w:ilvl="1">
      <AlternateContent xmlns="http://schemas.openxmlformats.org/markup-compatibility/2006">
        <Choice Requires="w14"><w:numFmt w:val="custom" w:format="001, 002, 003, ..."/></Choice>
        <Fallback><w:numFmt w:val="decimal"/></Fallback>
      </AlternateContent>
```

The XML writer invents a prefix for each undeclared attribute namespace (`p3:`) and redeclares the
default namespace for each undeclared element namespace. Both are well-formed, but neither is in
`mc:Ignorable`, so a consumer that does not understand the namespace must reject the content
rather than skip it. `Requires="w14"` is plain text to LINQ to XML, and here nothing declares
`w14`. Markup Compatibility (ECMA-376 Part 3) requires a `Requires` prefix to resolve.

| Consumer | Output before the fix | Output after the fix |
|---|---|---|
| Open XML SDK 3.5 validator (Office 2019) | `Sch_UndeclaredAttribute` on the `w15`/`w16cid` attributes, `MC_InvalidRequiresAttribute`, and `Sch_InvalidElementContentExpectingComplex` for a `w14` element in a style's `w:rPr`; the inputs validate clean | no errors |
| LibreOffice 24.2 (text export) | renders the `mc:Choice` branch (`001`); it does not require the prefix to resolve | same |
| Word | not tested here | root declarations and `mc:Ignorable` match the shape of Word-authored parts |

#### The fix

`PartNamespaces` records the namespace declarations and `mc:Ignorable` prefixes on the part roots
of the documents the output is built from. At the end of `IrMarkupRenderer.Render` and
`IrCompositeMarkupRenderer.Render`, it visits every part the render loaded. On each part's root
it declares every namespace that some name uses without a declaration in scope, and every prefix
that an `mc:` attribute or `mc:Choice/@Requires` lists but nothing declares, using the prefix the
input used. It then adds to `mc:Ignorable` each namespace that the part uses and an input listed
there. It never rebinds a prefix the root already uses. A part it does not change is not
rewritten.

#### Relevant code

- `Docxodus/Internal/PartNamespaces.cs` — the source declarations and the pass.
- `Docxodus/Ir/Diff/IrMarkupRenderer.cs`, `Docxodus/Ir/Diff/IrCompositeMarkupRenderer.cs` — the
  single call at the end of each render.

### Comparison output: shared bookmark ids, dangling note references, doubled singleton parts

**Status:** Fixed<br>
**Issue:** #840<br>
**Tests:** `Docxodus.Tests/DocxDiffPackageIntegrityTests.cs`, `Docxodus.Tests/BookmarkIdsTests.cs`

A comparison output combines content from two packages that each number their own bookmarks,
notes and relationships. These are three places where those numbers met.

#### Bookmark ids

Both documents number bookmarks from 0. When content from each survives, as a deleted paragraph
next to an inserted table, both copies of id 0 appear in the output:

```xml
<w:p><w:del ...><w:bookmarkStart w:id="0" w:name="LeftText"/>...<w:bookmarkEnd w:id="0"/></w:del></w:p>
<w:tbl>...<w:tr><w:trPr><w:ins .../></w:trPr>
  <w:bookmarkStart w:id="0" w:name="RightRow"/><w:tc>...</w:tc><w:bookmarkEnd w:id="0"/></w:tr></w:tbl>
```

The Open XML SDK validator reports `Sem_UniqueAttributeValue` on both `w:bookmarkStart` and
`w:bookmarkEnd`. It does **not** check that bookmark *names* are unique, so two copies of
`_GoBack` with different ids validate. Word's behaviour with repeated ids was not tested here.

The two-way renderer already made ids unique, but only for run-level markers in the body. Row-
and table-level markers (`w:tr`/`w:tbl` children), markers inside `m:oMath`, other stories, and
the consolidate renderer were not covered. `BookmarkIds` now renumbers across every story. The id
is an end's only link to its start, so the pass pairs markers before it renumbers them. An end
closes the earliest open start of its id on the same revision side: inside `w:del`/`w:moveFrom`,
a deleted paragraph mark, row or cell; inside `w:ins`/`w:moveTo`, an inserted one; or unchanged.
If no start on its side is open, it closes an unchanged start (or any start, when the end itself
is unchanged): a bookmark only the revised document has can open in a paragraph both documents
share and close in an inserted one, while the original's bookmark of the same id runs between
two deleted paragraphs. Only then does it close the earliest open start, so a deleted end never
closes an inserted start while a better one is open. An end with no start left is dropped.

Of the bookmarks sharing an id, one the comparison left untouched keeps it. ECMA-376 makes a
bookmark id unique per document, while the validator only checks per part, so the pass works
across stories; but two untouched bookmarks in different stories already shared their id in the
source and are left alone. A bookmark inside math or a drawing is renumbered like any other.
That content is compared by hashing it whole, and the hash now leaves out bookmark ids
(`IrHasher`), so a replaced equation whose bookmark was renumbered still reads as the original
after reject.

A bookmark only one document has can also straddle unchanged text, as above: its start bare in
the shared paragraph, its end inside `w:ins`. Reject kept the start and dropped the end.
`NormalizeBookmarks` now wraps the bare marker in the revision its partner is in.

#### Note references

The renumber pass that gives notes body-order ids took deleted notes from a queue for deleted
references. An original note paired with a revised note, while its own reference is deleted, is
not a deleted note. The queue was then one short, each later deleted reference took the next
note's definition, and the last had none. Deleted references now look up their note by their
(original) id, following a matched note to the revised id it was renumbered to. Separately, a
revised note with no blocks (`<w:footnote w:id="1"/>`, as in `WC/WC064-Footnote-Mod.docx`)
produced no note diff at all, so an output from an original without a footnotes part had a
reference and no part. Such a note now yields an empty insert, and the output carries it as the
input did.

A reference inside `w:moveFrom` is a deleted reference as much as one inside `w:del`; treating it
as live gave two swapped paragraphs' notes the same id. And the body and the notes can pair
differently. The body pairs references by position, so when both footnoted paragraphs are
rewritten both references stay equal. The notes pair by content, so the original's second note
can match the revised first, leaving the original's first note deleted and named by no reference.
It kept its original id, which the renumbered live notes now used (`Sem_UniqueAttributeValue` in
`footnotes.xml`). An unreferenced note whose id is taken now gets a fresh one. The equal
reference still names the revised note in both views, so after reject the first reference reads
the original's second note; making reject name the original's first note would take the body
diff and the note diff agreeing on which references correspond, which they do not today.

#### Doubled singleton relationships

The package may relate the main document part to only one styles, settings, numbering,
fontTable, theme, webSettings, footnotes, endnotes or comments part. The validator reports a
second one as `Pkg_OnlyOnePartAllowed`; with two `endnotes` relationships,
`WordprocessingDocument.Open(...).MainDocumentPart.EndnotesPart` throws "Sequence contains more
than one element". A duplicated settings part also brings `Sem_MissingReferenceElement` for the
separator notes it names.

The renderer registers each element it clones from the revised document, and after assembly
imports the parts those elements' relationship ids name from the revised package. Two paths put
original content inside a registered element. A paired table row was registered only after the
original's deleted cells and struck runs were added to it. A deleted paragraph's runs were fused
into an inserted paragraph that had already been registered (the shared-paragraph-mark shape
Word uses when a paragraph is replaced). A deleted picture's `r:embed="rId9"` was then resolved
in the revised package. When `rId9` named the revised document's endnotes, webSettings, theme
or styles part, that part was copied in under a second relationship of its type, and the picture
pointed at it. A row now registers only the pieces it clones from the revised document, and a
paragraph that is about to receive fused original runs hands its registration to its current
children first (`RenderState.KeepMediaRegistrationToCurrentChildren`).

Separately, `NormalizeBookmarks` re-closed a run-level start whose end sat outside a paragraph
(after a table's last row) with a synthetic end, repeating the id. It now counts an end wherever
it sits.

| Consumer | Before | After |
|---|---|---|
| Open XML SDK 3.5 validator (Office 2019) | `Sem_UniqueAttributeValue` on bookmark ids | no new errors |
| Open XML SDK `EndnotesPart` accessor | throws "Sequence contains more than one element" | returns the part |
| LibreOffice / Word | not verified | — |

#### Relevant code

- `Docxodus/Internal/BookmarkIds.cs` — pairing and renumbering; called from
  `IrMarkupRenderer.NormalizeBookmarks` and at the end of `IrCompositeMarkupRenderer.Render`.
- `IrMarkupRenderer.RenumberNoteIds` / `ReIdMatchedNotes`; `IrEditScriptBuilder.BuildOneStore`;
  `IrCompositeMarkupRenderer.ApplyCompositeNoteDiffs`.
- `IrMarkupRenderer.RenderModifyRow` — registers only right-sourced clones;
  `IrMarkupRenderer.EmitGapArranged` — narrows a registration before fusing original runs in.

---

### Table, row and property children out of schema order, and rowless tables

**Status:** Fixed<br>
**Issue:** #837<br>
**Tests:** `Docxodus.Tests/DocxDiffSchemaOrderTests.cs`, `Docxodus.Tests/SchemaChildOrderTests.cs`

#### The problem

The children of `w:tbl` (CT_Tbl), `w:tr` (CT_Row), `w:pPr` (CT_PPr) and `w:rPr` (CT_RPr /
CT_ParaRPr) form fixed sequences. The comparison renderer inserts and re-parents many of these
children — revision markers, `*PrChange` elements, whole shells — and each insertion site chose
its own position. One of them was wrong: marking a whole row inserted or deleted creates a
`w:trPr` for the `w:ins`/`w:del` marker with `AddFirst`, which lands ahead of a `w:tblPrEx` the row
already carries:

```xml
<!-- input row: property exceptions, no row properties -->
<w:tr><w:tblPrEx><w:tblBorders>…</w:tblBorders></w:tblPrEx><w:tc>…</w:tc></w:tr>
<!-- output before the fix: CT_Row requires tblPrEx, then trPr -->
<w:tr><w:trPr><w:del …/></w:trPr><w:tblPrEx>…</w:tblPrEx><w:tc>…</w:tc></w:tr>
```

The Word 2010 run properties (`w14:ligatures`, `w14:textFill`, …) have a slot of their own: the
Open XML SDK validator accepts them only after every WordprocessingML run property and before
`w:rPrChange` (`<w:b/><w14:ligatures/><w:rPrChange/>` validates; `<w:b/><w:rPrChange/><w14:ligatures/>`
and `<w14:textFill/><w:lang/>` do not). The `Order_rPr` table in `PtOpenXmlUtil.cs` ranks them
between `w:sz` and `w:szCs`, which the validator rejects, so that table's extension entries are not
used for this purpose.

Separately, a table whose every row is tracked-deleted and whose text was moved elsewhere
(`w:moveFrom` inside the deleted rows — Word writes this when a table's content is cut and pasted
with Track Changes on) accepted to a table with no rows. `RevisionProcessor` removes such rows in its
move passes — `RemoveRowsLeftEmptyByMoveFrom` drops a row whose cells the move emptied, and
`AcceptMoveFromRanges` drops every element wholly inside a `w:moveFromRange` — before
`AcceptAllOtherRevisionsTransform`, so the rows were already gone when the rule that drops a
wholly-deleted table looked for them. When the range opens before the table and closes as its last
child, the range also swallows `w:tblPr` and `w:tblGrid`, leaving an entirely empty `<w:tbl/>`:

```xml
<w:p>…<w:moveFromRangeStart w:id="10" w:author="A" w:name="move1"/></w:p>
<w:tbl><w:tblPr>…</w:tblPr><w:tblGrid>…</w:tblGrid>
  <w:tr><w:trPr><w:del …/></w:trPr><w:tc>…<w:moveFrom …>…</w:moveFrom>…</w:tc></w:tr>
  <w:moveFromRangeEnd w:id="10"/>
</w:tbl>
```

`DocxCompare.Compare` compares the accepted view of its inputs, so the shells reached the redline:
`TestFiles/RA001-Tracked-Revisions-01.docx` against `-02.docx` produced one table with `w:tblPr` and
`w:tblGrid` and no rows, and one entirely empty `<w:tbl/>`.

| Consumer | Output before the fix | Output after the fix |
|---|---|---|
| Open XML SDK 3.5 validator (Office 2019) | `Sch_UnexpectedElementContentExpectingComplex` on `w:tblPrEx`; `Sch_IncompleteContentExpectingComplex` on the empty `w:tbl`. A shell with `w:tblPr`/`w:tblGrid` and no rows passes (CT_Tbl lets the row group be empty) | no errors, no rowless table |
| Word | not verified here; a table with no rows is a known trigger for the "unreadable content" prompt | — |
| LibreOffice | not verified | — |

#### The fix

`WordprocessingMLUtil.OrderChildrenPerSchema` runs once at the end of `IrMarkupRenderer.Render` and
`IrCompositeMarkupRenderer.Render`, on every part the render loaded. It puts the children of each
`w:tbl`, `w:tr`, `w:pPr` and `w:rPr` into schema sequence using the existing `Order_pPr`/`Order_rPr`
tables and two small ones for CT_Tbl and CT_Row. It only moves nodes: a child the table does not
rank (a bookmark, a comment, whitespace) travels with the ranked child before it, Word 2010 run
properties go to their slot before `w:rPrChange` in their own schema sequence (`glow`, `shadow`,
`reflection`, `textOutline`, `textFill`, `scene3d`, `props3d`, `ligatures`, `numForm`, `numSpacing`,
`stylisticSets`, `cntxtAlts`), equal ranks keep their order, and a container already in order — and
a part with none out of order — is not rewritten.
`RevisionProcessor.AcceptRevisionsForPart` marks each table that has rows before accepting and, once the
revision transforms have run, removes each marked table left with none — whichever pass removed its
rows. A table that arrived without rows is left as it was.

Removing the shell has one consequence under `PreserveInputRevisions`: the renderer pairs each
accepted block with its original by walking both bodies in step, and the empty shell used to pair
with the original table. Without it, the walk met the original table where the accepted body had the
next paragraph and stopped, and every later block lost its preserved revisions. The walk now steps
over an original table that `RevisionProcessor.AcceptRemovesTable` says accepting removes. That
check accepts a copy of the table on its own through the same pipeline. This also fixes the older
case of a wholly-deleted table with no moves, which stopped the walk the same way. The removed table
itself is still not carried into the preserved output.

#### Relevant code

- `Docxodus/PtOpenXmlUtil.cs` — `OrderChildrenPerSchema` and its order tables.
- `Docxodus/Ir/Diff/IrMarkupRenderer.cs` (`MarkWholeRow`), `Docxodus/Ir/Diff/IrCompositeMarkupRenderer.cs`.
- `Docxodus/RevisionProcessor.cs` — `MarkTablesWithRows` / `RemoveTablesThatLostEveryRow`,
  `AcceptRemovesTable`.
- `Docxodus/Ir/Diff/IrMarkupRenderer.cs` — `AlignPreservedChildren` / `IsAcceptDiscarded`.

---

### Drawings from both compared documents share one set of drawing ids

**Status:** Fixed<br>
**Issue:** #860<br>
**Tests:** `Docxodus.Tests/DocxDiffDrawingIdTests.cs`, `Docxodus.Tests/DrawingIdsTests.cs`

#### The problem

Word numbers the drawings of a document through `wp:docPr/@id`, starting from 1, and keeps the ids
distinct across the body, headers, footers, notes and comments. A comparison that replaces one
drawing with another keeps both: the original's inside `w:del`, the revised document's inside
`w:ins`. Each keeps the id its own document gave it, so the two usually collide:

```xml
<w:p>
  <w:ins w:id="1" w:author="A"><w:r><w:drawing><wp:inline>…<wp:docPr id="1" name="Diagram 1"/>…</wp:inline></w:drawing></w:r></w:ins>
  <w:del w:id="2" w:author="A"><w:r><w:drawing><wp:inline>…<wp:docPr id="1" name="Chart 1"/>…</wp:inline></w:drawing></w:r></w:del>
</w:p>
```

VML text boxes have the same problem one level down, twice over:

- Word numbers VML shapes per document too (`<v:shape id="_x0000_s1026" o:spid="_x0000_s1026">`), so
  the deleted and the inserted text box usually carry the same `v:shape/@id`. A grouped drawing
  brings the same collision on `v:group` and `v:rect`.
- Word writes the shape type a text box uses (`<v:shapetype id="_x0000_t202" o:spt="202" …>`) once
  per part, just before the first text box, and every later text box refers to it
  (`<v:shape type="#_x0000_t202">`). The two documents each bring a copy, and the two copies usually
  differ only in `w14:anchorId`. A text box later in the document carries no definition of its own:
  it refers to whichever copy precedes it, and that copy may sit inside `w:del` or `w:ins`.

| Consumer | Duplicate `wp:docPr/@id` | Duplicate VML `id` (`v:shape`, `v:group`, `v:rect`, `v:shapetype`, …) |
|---|---|---|
| Open XML SDK 3.5 validator (Office 2019) | `Sem_UniqueAttributeValue` when the duplicates are in one part and outside `mc:AlternateContent`. The SDK's constraint is part-scoped. It did not report a duplicate planted between drawings in two `mc:Choice` branches of one header. | Part-scoped uniqueness constraints on each VML element's `id`, reported as `Sem_UniqueAttributeValue` on the element. VML that Word puts in `mc:Fallback` is not checked; a `w:pict` outside `mc:AlternateContent` is. |
| Word | not verified; Word writes ids that are unique across every story part | not verified |
| LibreOffice | not verified | not verified |

One duplicate is legitimate. Word writes the `mc:Choice` (DrawingML) and `mc:Fallback` copies of one
drawing with the same `wp:docPr/@id`, because they are the same object. A consumer reads only one
branch.

#### The fix

`DrawingIds.MakeUnique` runs once at the end of `IrMarkupRenderer.Render` and
`IrCompositeMarkupRenderer.Render`. It covers every story part: body, headers, footers, footnotes,
endnotes and comments.

- **`wp:docPr/@id`.** The pass walks every drawing in document order. The first drawing to use an id
  keeps it. A later drawing that uses the same id gets a new id above the highest id in use. Two
  drawings whose nearest common ancestor is an `mc:AlternateContent` are alternative copies of one
  object, so they keep sharing an id. Nothing in WordprocessingML refers to a `wp:docPr/@id`:
  hyperlinks (`a:hlinkClick`), charts and diagrams reach their parts through relationship ids.
  `pic:cNvPr/@id` inside a graphic is a separate id space, unique only within its `a:graphicData`; one
  real document renumbered it together with `wp:docPr/@id`, observed but not reproduced (see "Compare: a picture's
  non-visual id renumbered with its drawing id").
- **VML element ids.** In each part, the first VML element to use an `id` keeps it. A later
  duplicate gets `_x0000_s` plus a number above the part's highest (for Word's `_x0000_sNNNN` form),
  or the id with a numeric suffix. Alternative copies share an id, as for drawings. An
  `o:OLEObject/@ShapeID` or `w:control/@w:shapeid` names the shape written just before it, and
  follows that shape.
- **`v:shapetype/@id`.** A definition matters only if every shape can reach one in every view of the
  document: as redlined, with all changes accepted, and with all changes rejected. The pass acts on
  an id that has more than one definition, or whose single definition some shape can lose. For
  example, a text box inserted before an existing one carries the only definition, and rejecting the
  insertion takes it away.
  - When every definition of the id is equivalent (the same elements and attribute values, ignoring
    `w14:anchorId` and namespace declarations), exactly one is kept. It is the first definition if
    no revision mark, Markup Compatibility branch, text box or tracked table row encloses it.
    Otherwise it is a copy, without `w14:anchorId`, in a new untracked `w:r/w:pict` at the start of
    the paragraph holding the first reference, or of the part's first such paragraph. That position
    survives every view, and the built-in `_x0000_t202` id is kept, so no shape is repointed.
  - When the definitions differ, or no paragraph can hold the copy, the first keeps its id. Each
    shape is bound to the nearest definition before it that is present in every view the shape is
    in: after it if none before qualifies, and failing both, the nearest before it. A later
    definition is removed if an equivalent kept definition is present wherever it is. Any other
    later definition gets a new id (`_x0000_t202_1`), and its shapes are updated to match.

  A simpler rule, where each shape uses the nearest definition before it and the later copy is
  renamed, fails in the usual case. The comparison writes the deleted copy, then the inserted copy,
  then the rest of the document. An unchanged text box further down then binds to the inserted copy
  and loses it when the changes are rejected.

#### Relevant code

- `Docxodus/Internal/DrawingIds.cs` — the pass.
- `Docxodus/Ir/Diff/IrMarkupRenderer.cs`, `Docxodus/Ir/Diff/IrCompositeMarkupRenderer.cs` — the
  single call at the end of each render.
- `Docxodus/Ir/IrReader.cs` — a `w:pict` that holds only `v:shapetype` definitions draws nothing,
  so the IR treats it as non-content, like `w:lastRenderedPageBreak`. Without that, the run the pass
  adds would count as a change, and accepting the redline would not reproduce the revised
  document's content.

---

## Paragraph Layout

### `w:lineRule="auto"` is a multiple of the FONT's line box, not of font-size

#### Symptom

Every line of body text sits too close to the next, and the error compounds down the page. It is
invisible in a single line and obvious after twenty. Where the laid-out text height *is* a
rendered dimension — a `spAutoFit` DrawingML textbox, whose height is its content — the same error
surfaces as a visibly undersized box.

#### Minimal XML reproducer

```xml
<w:pPr>
  <w:spacing w:line="259" w:lineRule="auto"/>
</w:pPr>
<w:r><w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/></w:rPr><w:t>…</w:t></w:r>
```

`w:line="259"` with `w:lineRule="auto"` is Word's own default for documents created since Word
2013, so this is the common case, not an exotic one.

#### The corner case

ECMA-376 defines `w:lineRule="auto"` as specifying line spacing in **240ths of a line**. The
ambiguity is what "a line" means, and it is not the font size: it is the font's own single-line
height — ascent + descent + line gap, from the font's metrics.

CSS has no equivalent base. Both `line-height: 107.9%` and `line-height: 1.079` resolve against
**font-size**, i.e. the em square. For Calibri (and its metric-compatible substitute Carlito) the
font's natural line box is ≈1.22 em, so a percentage translation under-measures every line by
that ratio — about 19% — regardless of how faithfully the 259/240 arithmetic itself is done.

At 11pt (14.667px):

| Model | Line height |
|---|---:|
| `line-height: 107.9%` (percentage of em square) | 15.69px |
| 1.0792 × the font's line box (1.22 em ≈ 17.91px) | **19.33px** |
| LibreOffice, measured | **19.33px** |

Note that `w:line="240"` (exactly single) is the special case where doing nothing is right: CSS
`line-height: normal` already *is* the font's natural line box. The error only appears once the
multiplier differs from 1 — which is precisely Word's modern default.

#### Renderer comparison

| Renderer | 11pt Calibri, `w:line="259" w:lineRule="auto"` |
|---|---|
| Word | multiple of the font's single-line height |
| LibreOffice | 19.33px line advance (measured from PDF text extents at 96 DPI) |
| Docxodus (before) | 15.69px — `line-height: 107.9%` |
| Docxodus (after) | 19.33px — `line-height: normal` + `calc(1lh * 1.079)` |

#### The fix

CSS's `lh` unit is the missing base. The paragraph keeps `line-height: normal`, so `1lh` on each
direct inline child resolves to the browser's native line box for that paragraph's font, and
`calc(1lh * var(--docx-auto-line-spacing))` multiplies it. Applying it to the children rather than
the paragraph avoids a self-reference in the paragraph's own `line-height`. Nothing font-specific
is hard-coded, so the result follows whatever font actually resolves.

A child that already declares an explicit `line-height` is skipped — the compacted pieces of a
`w:br` carry `line-height: 0` precisely so they cannot contribute a line box.

#### Relevant code

- `Docxodus/WmlToHtmlConverter.cs` — `CreateStyleFromSpacing` (derives the multiplier),
  `ApplyAutomaticLineSpacingToInlineContent` (applies it), `DefineParagraphStyle` (enables it).

#### Tests

- `Docxodus.Tests/HtmlConversionOpsTests.cs` — `HCO073_PointSuffixedAutoLineSpacing_NormalizesToTwipsBeforeDerivingCss`
- `npm/tests/drawing-autofit-height.spec.ts` — the auto-fit textbox height that this drives
- `npm/tests/toc-line-geometry.spec.ts` — TOC entry line boxes

#### History

PR #372 introduced the native-line-box model but enabled it only for *empty* paragraph marks,
which is what pagination parity needed at the time; populated paragraphs kept the percentage
fallback. Issues #396 (DrawingML textbox auto-fit height) and #397 (TOC line height) were both
traced to that remaining fallback.

#### Chromium rounds `normal` to a whole pixel (issue #850)

The `lh` model above inherits one more error. Chromium sizes a `line-height: normal` line from the
font's natural line height, but rounds it to a whole CSS pixel (0.75 pt) first. Explicit lengths keep
Chromium's 1/64-pixel layout precision, so the rounding comes from `normal` alone. `calc(1lh * m)`
multiplies the rounded value.

| 11 pt Carlito (natural height 2500/2048 em) | Line pitch |
|---|---:|
| Font metrics | 13.428 pt |
| Chromium `line-height: normal` | 13.500 pt (18 px) |
| Docxodus export before #850 | 13.500 pt |
| Docxodus export after #850 | 13.43 pt (within 1/64 px) |

The 0.07 pt per line accumulates down a page. For 12 pt Liberation Sans, which is metric-compatible
with Arial, the error is 0.30 pt per line, so it moves page breaks.

| 12 pt Arial / Liberation Sans, single | Line pitch |
|---|---:|
| Word, as measured in #850 | 13.68 pt |
| Font metrics (`hhea`: 1854 + 434 + 67 per 2048) | 13.80 pt |
| Docxodus export before #850 | 13.50 pt (0.18 pt short of Word) |
| Docxodus export after #850 | 13.80 pt (0.12 pt long of Word) |

The fix removes Chromium's rounding and follows the font's own metrics. For Carlito/Calibri, all three
metric sets (`hhea`, `typo`, `win`) give the same 1.2207 em, so that is also Word's height. For Arial,
the sets disagree: `win` gives 13.41 pt and `typo` 13.06 pt. None reproduces the 13.68 pt Word figure
in #850, which has no recorded fixture to check against. The recorded Word fixture of #908 settles it:
Word's own single-spaced 12 pt Arial pitch averages 13.84 pt (13.75, 13.75 and 14.02 between four lines),
which matches the `hhea` height the export now uses.

Exact and at-least heights had a converter-side quantization of the same kind: they were formatted
with one decimal, so `w:line="253"` (12.65 pt) rendered as 12.7 pt. They now keep twentieths of a
point (`{0:0.0#}pt`). The paginated export now runs `applyUnroundedNormalLineHeights`
(`npm/src/line-metrics.ts`) before pagination. It gives every element whose computed line height is
`normal` an explicit height for its own font, measured at 10000 px to reduce rounding of its
ascent, descent and line gap. Firefox caps rendered fonts at 2000 px while retaining the requested
computed size: a 10000 px probe therefore produced roughly one fifth of the correct line height
and overlapping paginated text (#1424). A once-per-document capability probe detects when doubling
the font size leaves its rendered height unchanged. In that browser both natural-height and descent
probes use 1000 px; Chromium retains the 10000 px precision required by the long-line controls below.
The converter's output is unchanged. Since issue #1151 the paginator itself runs the same pass on its
staging tree, so the paginated view and the paginated editor lay single-spaced lines out at the same
unrounded pitch as the export; after the export's earlier pass no line height is `normal`, so the
paginator's pass changes nothing there. The paginated editor runs it again on each block it renders
afresh after an edit (`wireBlock` in `npm/src/editor.ts`), so an edited paragraph keeps the page's
pitch. For the 11pt Times New Roman body of the NVCA model charter that is 12.65pt a line instead of
12.75pt, and 11.50pt instead of 12pt for its 10pt notes (Times New Roman's `hhea` height is
2355/2048 = 1.1499 em; LibreOffice advances 12.65pt and 11.55pt). Word's baseline placement
for `auto` multiples (extra leading below the text, not split around it) is the next section.
Tests: `npm/tests/export-line-pitch.spec.ts`.

#### Word puts the extra height of `auto` multiples below the text (issue #908)

A `w:lineRule="auto"` multiple above 1 makes each line taller. Word adds all the extra height **below**
the text: a line's baseline sits where single spacing would put it. CSS splits extra leading in half,
above and below the glyphs, so before #908 every line of a 1.15 or double-spaced paragraph sat half the
extra lower than Word's.

Reproducer: `npm/tests/fixtures/line-baselines.docx`, one paragraph per page at the 72 pt top margin:

```xml
<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="276" w:lineRule="auto"/></w:pPr>
  <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr>
    <w:t>CASE1 The quick brown fox…</w:t></w:r></w:p>
```

Baselines in pt from the top of the page. Word's are the text origins of its own PDF export, recorded in
`npm/tests/fixtures/line-baselines.word.json` (Word for the web, File > Export > Download as PDF):

| 11 pt Calibri | Word, line 1 | Word, lines 2–4 | Docxodus before #908, line 1 | Docxodus after #908, line 1 |
|---|---:|---|---:|---:|
| single (240) | 82.53 | 95.78, 109.28, 122.80 | 81.75 | 81.75 |
| 1.15 (276) | 82.53 | 98.03, 113.53, 128.80 | 83.25 | 81.75 |
| double (480) | 82.53 | 109.28, 136.30, 163.05 | 88.50 | 81.75 |

12 pt Arial behaves the same way: Word's first line sits at 83.28 pt at all three spacings. The export put
it at 82.50, 84.00 and 89.25 pt before the fix, and at 82.50 pt for all three after it. (The export's
values are measured in the DOM with Chromium placing baselines on whole CSS pixels, so the 1.15 shift reads
1.5 pt rather than its exact 1.0 pt.)

- **The extra height goes below the text.** The first baseline is identical at every multiple, and
  later lines advance by the multiple of the natural height (Calibri: 13.42, 15.42, 26.84 pt; the
  font's `hhea` height is 13.43 pt).
- **Whole-pixel rounding, fixed in #942.** Word sets a baseline its natural line height *L* less the
  font's descent *D* below the line's top: Calibri 1.2207 − 0.2686 = 0.952 em (10.47 pt at 11 pt), Arial
  1.1499 − 0.2119 = 0.938 em (11.26 pt at 12 pt; the ascent with the line gap above it). Chromium rounds
  the ascent and descent to whole pixels and floors half the remaining leading, so the exported first line
  sat one pixel (0.78 pt) above Word's for both fonts, every later line with it. (CSS also splits a line
  gap half above and half below the text, where Word puts it all above; Arial has a small one.) The
  first baselines at 1.15 and double now agree with single spacing to within 0.02 pt:

  | First baseline, pt from the page top | Word | Docxodus before #942 | after |
  |---|---:|---:|---:|
  | 11 pt Calibri / Carlito | 82.53 | 81.75 | 82.47 |
  | 12 pt Arial / Liberation Sans | 83.28 | 82.50 | 83.25 |

  `alignBaselinesToWord` (`npm/src/line-metrics.ts`) runs in the export once the page tree is final.
  Since issue #1151 the read-only paginated view (`paginateHtml`, the React viewer) runs it too, at
  the end of pagination (`PaginationOptions.alignBaselinesToWord`); the paginated editor does not,
  since text typed into a moved box would not move with it. Once the view's lines took the font's
  unrounded height (#1151), Chromium's whole-pixel baseline rounding fell differently and moved
  some first lines a pixel; on the seven corpus cases with a Word reference, the aligned view's ink
  extents match Word's or come within one pixel of them.
  For each paragraph whose line height is its font's natural height it computes Word's offset, *L* − *D*
  (*D* read from the canvas at 1000 px), measures Chromium's in a probe shaped like the paragraph's first
  line, and moves each direct inline child by the difference with relative positioning, so no line box
  changes. It runs after the export's clipping check on purpose: a glyph moved down stays inside its line,
  but its inline box (the font's rounded ascent plus descent, which can be taller than the line) can pass
  a page band's bottom edge by a pixel, and the check counts relatively positioned boxes. Run before
  pagination, it failed a footnote continuation as clipped. A child that sits off the baseline is not used as the probe (a raised run would otherwise have
  its raise "corrected" away), and a child holding an image, an SVG or a positioned element is not moved.
  Exact line heights and at-least minima that enlarge a line retain their separate placement policies.
  Uniform body text whose natural height exceeds an at-least minimum uses the natural baseline (#1566).
  Chromium's printed PDF snaps text origins to whole pixels, so in print the fix shows as landing on Word's
  pixel.
- **A raised run (`w:position`) grows Word's line.** CASE6 raises "raised" by 3 pt on the first line
  of a 1.15 paragraph. Word moves that line's baseline down 3 pt to make room, and every later line
  with it:

  | pt from the page top | raised run | rest of line 1 | line 2 |
  |---|---:|---:|---:|
  | Word | 82.53 | 85.53 | 101.03 |
  | Same paragraph without the raised run (CASE1) | — | 82.53 | 98.03 |
  | Docxodus before #941 | 78.72 | 81.72 | 97.16 |

  The converter raised the run with relative positioning, which does not grow the line. Since #941 it
  raises it with `vertical-align: <raise>pt`, which grows the line upward by the raise exactly as Word
  does (`ConvertRun` in `Docxodus/WmlToHtmlConverter.cs`).
- **A lowered run (negative `w:position`) grows Word's line downward.** CASE7 lowers "lowered" by 3 pt
  on the first line of a 1.15 paragraph. Word leaves that line's baseline where it was, draws the run
  3 pt below it, and makes the line 3 pt taller underneath, so every later line moves down 3 pt. That
  puts CASE7's later lines exactly where CASE6's are: both shifts grow the line by the same amount, one
  above the baseline and one below.

  | pt from the page top | rest of line 1 | lowered run | line 2 | line 3 |
  |---|---:|---:|---:|---:|
  | Word | 82.53 | 85.53 | 101.03 | 116.55 |
  | Same paragraph without the lowered run (CASE1) | 82.53 | — | 98.03 | 113.53 |

  Until #948 the converter lowered the run with relative positioning, which leaves the later lines where
  CASE1 has them. It now uses `vertical-align: -<drop>pt`, as for the raised case: the run's inline box
  moves down and the line box grows to hold it.

**Fix.** `ApplyAutomaticLineSpacingToInlineContent` (`Docxodus/WmlToHtmlConverter.cs`). Each direct inline
child keeps the multiplied `line-height: calc(1lh * m)` as before, so every line box is exactly what it was,
and is moved up by half the extra with relative positioning:
`top: min(0px, calc(1lh * (1 / m - 1) / 2))`. In `top`, `1lh` is the child's own height mN, so this is
−(m − 1)N/2, and nothing for a multiple below 1. A raised or lowered run's own `w:position` offset is added
in the same `calc()`. A child positioned some other way, or holding an image, an SVG or an absolutely
positioned descendant (a floating drawing, for which a relative child would become the containing block), is
not moved.

A first attempt instead raised each child with `vertical-align` and the single line height, which lets the
layout itself put the glyphs at the top. It changed line heights whenever a run's font differs from its
paragraph's font, because the line box is then the union of differently shaped boxes: a tab-leader
screenshot came out 3 px shorter. Relative positioning cannot change layout. Its cost is that Chromium puts
each line's baseline on a whole pixel before the offset applies, so a multiple-spaced first line can read up
to a pixel off a single-spaced one (#942).

The same measurement exposed an export bug. The paginated export's font resolver restyled only elements that
hold text, so a paragraph's own line box, which every multiple is built on, kept its requested family and
fell back to whatever the machine had installed. The resolver now also gives every rendered element whose
font matches a resolved request that face (`npm/src/font-runtime.ts`, `collectFontInventory`).

Tests: `npm/tests/export-line-baselines.spec.ts`. It lays the fixture out with subsets of Carlito and
Liberation Sans (Calibri's and Arial's metrics) served through the export's font resolver, measures
baselines in the DOM, and compares them with Word's.

### A paragraph's line box comes from the fonts on its lines, not its mark (#940)

Word sizes each line from the fonts actually on it. A paragraph mark left at the document default does not
make the paragraph's lines taller when its runs use a different, shorter font:

```xml
<!-- docDefaults: Calibri 11 pt. The mark has no w:rPr. -->
<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr>
  <w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr>
    <w:t>CASE3 The quick brown fox…</w:t></w:r></w:p>
```

| Line pitch, 12 pt Arial runs under a default Calibri mark | |
|---|---:|
| Word (Word for the web PDF export) | 13.84 pt average (13.75, 13.75, 14.02) |
| Docxodus before #940 | 14.65 pt |
| Docxodus after #940 | 13.80 pt |

Word's baselines do not depend on the mark here. The first Word capture for #908 was of a version of
`line-baselines.docx` whose marks were plain; after the marks were given the runs' font, Word was re-captured
and gave identical baselines. `npm/tests/fixtures/line-baselines-plain-marks.docx` is the current fixture
with plain marks again, checked against that same record.

**Why Docxodus differed.** The converter took the `<p>`'s `font-family` from the mark (`PtOpenXml.FontName`
on the paragraph) and its `font-size` from the largest run. The paragraph's own line box (its CSS strut)
was then Calibri at 12 pt, 1.2207 em × 12 pt = 14.65 pt: a family-and-size pair that exists nowhere in the
document, taller than every line. Every `auto` multiple is also built on that strut (`1lh`).

**Fix.** `DefineStrutFont` (`Docxodus/WmlToHtmlConverter.cs`) takes the family and the size from the same
run, the first of the largest size, so the strut is never taller than that run's own line. A paragraph with
no runs keeps its mark's font.

Tests: `HCO100_*` in `Docxodus.Tests/HtmlConversionOpsTests.cs`, and the plain-mark case in
`npm/tests/export-line-baselines.spec.ts`, which serves Calibri and Arial as two different faces.

### A paragraph mark taller than its runs does not make any line taller (#949)

The pilcrow sits on a paragraph's last line, so a mark much larger than the text might be expected to make
that line taller. Word for the web says it does not. `line-baselines.docx` CASE8 and CASE9 are three lines
of 10 pt Calibri under a 20 pt Calibri mark, at single and 1.15 spacing. Each is followed on its page by a
plain 10 pt paragraph (AFTER8, AFTER9), whose first baseline shows how tall the last line was:

```xml
<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/>
    <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="40"/></w:rPr></w:pPr>
  <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="20"/></w:rPr>
    <w:t>CASE8 The quick brown fox…</w:t></w:r></w:p>
```

| Baselines, pt from the page top | line 1 | line 2 | line 3 (holds the mark) | next paragraph |
|---|---:|---:|---:|---:|
| Word, single (CASE8) | 81.53 | 93.78 | 105.78 | 118.05 |
| Word, 1.15 (CASE9) | 81.53 | 95.53 | 109.53 | 123.55 |

Every step is one ordinary 10 pt Calibri line: 12.0–12.27 pt single, 14.0–14.02 pt at 1.15 (10 pt Calibri's
natural height is 12.21 pt). The first baseline, 81.53 pt, is 10 pt Calibri's ascent below the margin. The
20 pt mark grows neither the last line nor any other.

Docxodus already matches, because `DefineStrutFont` (#940) sizes the paragraph's strut from its runs and
the mark draws no glyph. The fixture case is a regression guard: with the strut at the mark's 20 pt, the
second baseline lands 15.96 pt below the first instead of Word's 12.25 pt.

Tests: the #949 case in `npm/tests/export-line-baselines.spec.ts`.

### Precision loss before auto-spacing (#1124)

The related #1124 controls in `TestFiles/BaselineFlow/word-observations.json` expose a smaller
precision loss in plain-paragraph export. For example, `w:spacing w:line="276"
w:lineRule="auto"` means a 1.15 multiple. Rounding the resolved natural height to twips and
flooring the product shortens every line. Native Word long-paragraph controls at 10, 13 and
16 points demonstrate the accumulated error independently of the paragraph's page origin.

| Measurement on the 13pt Arial control | Baseline pitch / accumulated difference |
| --- | --- |
| Native Word for the web PDF | 17.2014pt average within the captured page segment |
| Docxodus before the precision correction | 17.15pt pitch; up to 0.72pt relative baseline error |
| LibreOffice | Not measured for this specific control |

`npm/src/word-text.ts` now retains the resolved font height through the spacing multiple.
The shared probe in `npm/src/line-metrics.ts` also measures at 10000px: a 1000px Liberation
Serif probe reports a 1.149 height ratio, whereas 10000px reports 1.1499, close to the font's
2355/2048 ratio. The native assertions in `npm/tests/word-baselines.spec.ts` cover both this
probe loss and premature line rounding. These are relative-pitch observations, not a claim
that every Word PDF glyph or raster matches.

Matching line inventories also leave a distinct horizontal error when the painter copies
the browser's hinted word starts. Native 11pt and 12pt glyph-gap controls retain each raw PDF
coordinate; independent font-table expectations check natural word advances and alignment
without assuming that Word's PDF placement quantization is a universal grid. The zero-fit
path now preserves inline flow geometry while painting the same unrounded font advances
used for newly fitted lines. Unsupported break controls retain their existing DOM path.

The original agreement exposes a provider conflict: with the exact Liberation Serif glyph
outlines and advances embedded in the Word capture, retaining the auto-spacing precision
improves the local Word raster diagnostic while reducing its agreement with the preserved
LibreOffice reference. Both raw references and the historical score remain unchanged. This
observation does not exempt the case from the existing CI regression gate.

### An accumulated line-spacing error can resemble a top-margin deviation

#### Symptom

In `DB012-Lists-With-Different-Numberings.docx`, later list lines once appeared about 28px lower
in Docxodus than in LibreOffice. Because the section declares a 1701-twip top margin and the first
content is a list, the shift was initially attributed to different top-margin import behavior.

#### Relevant XML

```xml
<w:sectPr>
  <w:pgSz w:w="11906" w:h="16838"/>
  <w:pgMar w:top="1701" w:right="1134" w:bottom="1701" w:left="1134"
           w:header="708" w:footer="708" w:gutter="0"/>
</w:sectPr>
```

At 96 DPI, 1701 twips is 113.4px. Glyph ink begins a few pixels below that content edge because
the ink bounds measure the font's painted pixels, not the top of its line box.

#### Renderer comparison

The fixture was rendered through Microsoft Graph's Word DOCX-to-PDF conversion and rasterized
under the benchmark's 96-DPI contract. The current Docxodus and LibreOffice artifacts use the
same page size and font-substitution contract.

| Renderer | Page (px) | First ink row | Last ink row |
|---|---:|---:|---:|
| Microsoft Graph Word conversion | 794 × 1123 | **117** | 365 |
| LibreOffice 25.8.7.3 | 794 × 1123 | **117** | 365 |
| Docxodus | 794 × 1123 | **118** | 365 |

The one-row first-glyph difference is rasterization, not layout. Docxodus and LibreOffice have
exact tolerant ink geometry (F1 1.00000), while Word independently confirms the same page-top
position. There is no top-margin deviation to emulate or renderer fix to make.

#### Analysis

The apparent 28px displacement grew with each line. That is the signature of the automatic line
spacing defect described above, not a constant page-origin offset. Once `w:lineRule="auto"` was
measured against the font's native line box, the accumulated displacement disappeared without any
change to `w:pgMar` handling. The `numbered-lists` corpus case is therefore an `environment`
residual (substituted-font rasterization), not a `reference-deviation`.

#### Evidence and tests

- `npm/tests/visual-parity/word-reference.json` records the Word page geometry, ink bounds,
  fixture hash, capture environment, and first-line measurement.
- `npm/tests/visual-parity-word-reference.spec.ts` validates that the corpus disposition cannot
  cite Word evidence unless the corresponding measurement is committed.
- `npm/tests/visual-parity/ratchet.json` records the current Docxodus/LibreOffice F1 of 1.00000.

### Cached TOC field results suppress hyperlink presentation

#### Symptom

A cached table of contents rendered blue and underlined in Docxodus while both Word and
LibreOffice rendered its entries black. An ordinary hyperlink using the same paragraph and
character styles remained blue and underlined in Word.

#### Minimal XML reproducer

```xml
<w:r><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:instrText> TOC \o "1-3" \h </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:hyperlink w:anchor="_Toc425251205">
  <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>
    <w:t>The first heading</w:t></w:r>
</w:hyperlink>
<!-- cached entries may span paragraphs -->
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

with, in `styles.xml`:

```xml
<w:style w:type="character" w:styleId="Hyperlink">
  <w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/>
  <w:rPr><w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr>
</w:style>
```

#### The corner case

`w:hyperlink` alone does not imply an appearance. Here the run explicitly references the
`Hyperlink` character style, which declares blue and underline, but Word applies a higher-level
presentation rule to hyperlinks in the cached result of a complex `TOC` field. That field context,
not the `TOC1` paragraph style or the anchor name, suppresses those two properties.

The Word-reference capture of `HC022-Table-Of-Contents.docx` was rasterized at 96 DPI. In the TOC
entry region `(90,135)–(730,220)`, Word contains **0 blue pixels**, while blue content elsewhere on
the same page rules out a global color or export artifact.

| Context | Word presentation |
|---|---|
| Hyperlink inside the cached `TOC` result | Underlying TOC color; no underline |
| Ordinary hyperlink with the same `TOC1` + `Hyperlink` styles | `#0563C1`; underlined |

#### Analysis

The renderer already annotates every OOXML element with its enclosing complex-field stack before
HTML transformation. `FieldRetriever` now recognizes `TOC` and exposes whether a run belongs to its
cached result. Run styling then removes `color` and only the `underline` decoration for a
`w:hyperlink` in that context. It removes the properties rather than writing black, so the text takes
the color around it. Formatting assembly has merged the paragraph's style into each run by then, so a
color from a TOC paragraph style goes too, not only the Hyperlink style's (Word was not measured for
that case); a color the run sets itself stays, since #1878 (below).

#### Relevant code

- `Docxodus/FieldRetriever.cs` — parses `TOC` and identifies its cached result across paragraphs.
- `Docxodus/WmlToHtmlConverter.cs` — applies cached-field presentation after normal run-style
  resolution.

#### Tests

- `Docxodus.Tests/FieldRetrieverTests.cs` — pins cross-paragraph result scope and proves it ends at
  `w:fldCharType="end"`.
- `npm/tests/toc-line-geometry.spec.ts` — uses an actual cached `TOC` field plus an ordinary
  same-style hyperlink control; it pins both presentation contexts and unchanged line geometry.

#### A trap when reducing this to a generated document

A programmatically built package needs a **`DocumentSettingsPart`** for character-style resolution
to run at all. Without `word/settings.xml`, the converter still emits the style's CSS *class* on the
run but generates an **empty rule** for it, so `w:rStyle` silently loses every declared property and
the reduced case appears to pass without exercising suppression. This is the same requirement
CLAUDE.md notes for programmatic .NET test documents.

#### The field forms of a link (issue #1870)

A contents entry, like any link, can be written three ways: a `w:hyperlink` (what the reproducer above
uses), a complex `HYPERLINK \l "_Toc…"` field nested in the `TOC` field's result, or a simple
`w:fldSimple` one. A link outside a table of contents can be written as a simple field too:

```xml
<w:p>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText> HYPERLINK \l "_Toc1" </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>Entry</w:t></w:r>
  <w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:tab/></w:r>
  <!-- PAGEREF _Toc1 \h field -->
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
</w:p>
<w:p><w:fldSimple w:instr=" HYPERLINK &quot;https://example.test/&quot; "><w:r><w:t>Simple</w:t></w:r></w:fldSimple></w:p>
```

Measured on authored fixtures (the Hyperlink character style declares `0563C1` and an underline;
each table of contents is a complex `TOC \o "1-3" \h \z \u` field over two paragraphs, with a
leader tab and a nested `PAGEREF`):

| Case | Word reference PDF | LibreOffice 25.8 | Docxodus before | Docxodus after |
|---|---|---|---|---|
| Simple HYPERLINK field to an address, plain run | link; black | link; black | no `<a>` | link; black |
| Simple HYPERLINK field, run in the Hyperlink style | link; `#0563C1`, underlined | same | no `<a>` | same as Word |
| TOC entry as `w:hyperlink` | black, no underline | link; black | link; black (#427) | unchanged |
| TOC entry as a complex HYPERLINK field | black, no underline | link; black | no `<a>`; blue, underlined | link; black |
| TOC entry as a simple HYPERLINK field | black, no underline | link; black | no `<a>`; blue, underlined | link; black |
| The same complex or simple field outside the TOC | `#0563C1`, underlined | link; same | blue, underlined | link; same |

Word's PDF has a link annotation for each simple field to an address; it writes none for a `\l`
location in any form, `w:hyperlink` included, so for those LibreOffice is the evidence that the
entry is a link. Word therefore applies the #427 rule to a contents entry in any of the three forms,
and draws a simple field's link as it draws the other two.

Docxodus had three gaps. A `w:fldSimple` fell through to its runs, with no `<a>`. A HYPERLINK field
nested in another field's result became a link only with `StampReferenceFields`; by default the
`TOC` field's group converted its content run by run, and under tracked changes so did a `w:ins` or
`w:del` holding an entry's whole field. And the TOC rule asked for a `w:hyperlink` ancestor. Now
`FieldRetriever.IsFieldResult` counts a `w:fldSimple` ancestor as a field result, so the converter's
single "inside a link" test (`IsInsideLink`) covers all three forms and the TOC rule uses it; a field
nested in another's *result* converts as it does at the top level, in a revision mark too (a field
nested in an *instruction* only feeds it: see "A field nested in another field's code (#1875)"); and both field forms build their
`<a>` in one place (`HyperlinkFieldLink`). Not covered then: a complex field inside a `w:fldSimple`,
whose content converted element by element (it converts as a field since #1878, below), and parts
the converter does not annotate with field information (notes, headers and footers are annotated in
every mode since #1876). Tests: `Docxodus.Tests/WmlToHtmlConverterFieldLinkStyleTests.cs`,
`Docxodus.Tests/FieldRetrieverTests.cs`.

A known limit of the rule as #1870 left it, in every form: Word drops only the Hyperlink style's
colour and underline, not the run's own. In a Word reference PDF of authored entries, a run in the
Hyperlink style with a direct `<w:color w:val="FF0000"/>` prints red as a `w:hyperlink` entry and as a
field entry (with no underline), and a run with a direct `<w:u w:val="double"/>` keeps its double
underline; LibreOffice agrees. Docxodus removed the run's colour and underline whatever their source,
because the converter merges styles into each run's properties before it renders, so the rule could
not tell the style's colour from a direct one. Before #1870 a field-form entry kept a direct colour
(with the style's underline); #1870 made it lose it, as a `w:hyperlink` entry already did. Since #1878
(below) an entry keeps a colour or underline its run sets itself, in every form.

#### The run's own colour and underline (issue #1878)

Authored entries, each run in a `TOC \o "1-3" \h \z \u` field's result (the Hyperlink style declares
`0563C1` and a single underline; `Accent` is a second character style with `00B050` and a wavy
underline). The Word reference PDFs cover entries written as a `w:hyperlink` and as a HYPERLINK field;
LibreOffice was checked on all three forms, the simple field too, with the same result in each:

```xml
<w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:color w:val="FF0000"/></w:rPr><w:t>Red</w:t></w:r>
<w:r><w:rPr><w:u w:val="double"/></w:rPr><w:t>Double</w:t></w:r>
<w:r><w:rPr><w:u w:val="double"/></w:rPr><w:tab/></w:r>
```

| Run in a contents entry | Word reference PDF | LibreOffice 25.8 | Docxodus before | Docxodus after |
|---|---|---|---|---|
| Hyperlink style and a direct `FF0000` | red, not underlined | red, not underlined | plain | red, not underlined |
| A direct double underline, no style | double underline | double underline | plain | double underline |
| Hyperlink style, nothing direct | plain | plain | plain | plain |
| `Accent` style, nothing direct | not measured | plain | plain | plain (unchanged) |
| A tab in a run with a direct double underline | not measured | double line under the leader | no line | double line across the tab |

So the rule drops what the entry's styles give its runs and keeps what a run sets itself. Formatting
assembly merges styles into each run's `w:rPr` before the converter renders, so the converter now
records, before assembly, which runs set `w:color` or `w:u` themselves
(`StampDirectColorAndUnderline`, as balloon wording records direct properties for #1300), and the TOC
rule (`ApplyFieldResultPresentation`) leaves those alone. Only a part that holds a TOC field is
recorded, the field found as the converter's own field reader (`FieldRetriever`) reads its code (in
any case, across the runs it is split over, in `w:delInstrText` for a deleted field, or as a
`w:fldSimple`), so a document without one pays only for that check: on `NVCA-Model-COI.docx`, which
has none, recording every run added 0.84 MB (0.25%) to an HTML conversion's allocations, and the check
adds 16 KB. A colour or underline from any style, the Hyperlink style or another, is still dropped. A
tab follows its run's text (`AddTabLines` reads the same record), as LibreOffice draws it; Word was
not measured for a tab.

A complex field inside a `w:fldSimple` (Word does not normally write one, but the schema allows it)
now converts as it does in a paragraph, whichever kind of simple field holds it (a PAGE field in
paginated HTML, a reference with `StampReferenceFields`, a document field the converter cannot fill
in, a HYPERLINK, any other): a HYPERLINK field there is a link, and with `StampReferenceFields` a
`PAGEREF` in a contents entry written as a simple field is marked once (`SimpleFieldContent`). The
fields open around the simple field are not converted again inside it, also between the tabs of a
contents entry (`InnermostFieldAround`). Tests: `Docxodus.Tests/WmlToHtmlConverterLinkGapTests.cs`.

### Text before a tab that is longer than its line wraps; the tab advances from the last line

**Issue:** #891.

A paragraph whose text before a tab is longer than the line, here a long sentence followed by a
tab in a 3.25-inch table cell:

```xml
<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr>
  <w:p>
    <w:r><w:t>the parties agree that the supplier shall deliver the services described in the schedule within thirty days</w:t></w:r>
    <w:r><w:tab/><w:t>12.50</w:t></w:r>
  </w:p>
</w:tc>
```

| Renderer | Text before the tab | Tab advance |
|---|---|---|
| Word (as reported in #891) | wraps inside the cell | to the next stop after the pen on the last line |
| LibreOffice | not measured | not measured |
| Docxodus before the fix | one unwrapped line in a `white-space: nowrap` box **9 inches** wide | to the stop after that unwrapped line |
| Docxodus after the fix | wraps in normal flow | to the next stop after the estimated last-line pen |

**Why they differed.** `CalculateSpanWidthTransform` resolves each tab from a pen position it
accumulates by measuring the runs before it. It never knew how wide the line was, so it measured
the sentence as one unwrapped line. `TransformElementsPrecedingTab` then pinned the text in an
`inline-flex` box as wide as the chosen stop. The box forced the cell, and the table, past the
page, and the paginated export failed.

**Docxodus code.** `WmlToHtmlConverter.CalculateSpanWidthTransform` now carries the line width
down the tree: the section's text width for body paragraphs (`SectionTextWidthTwips`, per section),
the cell's grid width less its margins inside a `w:tc` (`CellTextWidthTwips`), the final section's
width in headers, footers and notes, and none inside text boxes or comments. When the pen at a tab
is past the line end (less the right indent), `PenAfterWrapping` lays the words out greedily to
estimate the pen on the last line. The tab resolves from there and is marked
`pt:TabAfterWrappedText`, which makes `TransformElementsPrecedingTab` leave the text in normal flow
instead of pinning it. Text that fits keeps the pinned layout. Converter HTML for all 694
`TestFiles` fixtures is byte-identical before and after the change.

**Tests.** `Docxodus.Tests/TabAfterWrappingTextTests.cs`, and the `#891` case in
`npm/tests/export-robustness.spec.ts`.

## Paragraph layout: a paragraph holding only a floating drawing keeps its line

**Status:** Fixed (2026-10) — issue #880.

### The corner case

A paragraph whose only content is an anchored (floating, `wp:anchor`) text box, shape or picture still
occupies one line: its paragraph mark's line, at the paragraph's font size and spacing. Only the drawing
leaves the text flow. The paginated view had lifted the drawing into the page box and left the paragraph
with a zero-height line, so everything after it moved up by one line.

### Minimal XML reproducer

```xml
<w:p><w:r><w:t>Before</w:t></w:r></w:p>
<w:p><w:r><w:drawing><wp:anchor …><wp:positionV relativeFrom="page">…</wp:positionV>
  <wp:wrapNone/>… a wps text box …</wp:anchor></w:drawing></w:r></w:p>
<w:p><w:r><w:t>After</w:t></w:r></w:p>
```

### Behavior table (top of "After", points from the top of the page; 72 pt top margin)

| Middle paragraph | LibreOffice 26.2 (measured, PDF text box) | Docxodus before | Docxodus after |
|---|---|---|---|
| floating text box only | 98.93 | one line higher than the empty case | same as the empty case |
| empty `<w:p/>` | 98.93 | — | — |
| none | 85.48 | — | — |

LibreOffice puts "After" exactly where it puts it after an empty paragraph. Word lays the paragraph mark
out the same way, per the issue's report; Word was not measured here, so its column is the reported
behavior rather than a measurement.

### Analysis

The converter gives a visually empty paragraph a placeholder run (a no-break space in the paragraph
mark's run properties) so it keeps a line box. Its content test counted any `w:drawing`, including a
floating one, as content, so an anchor-only paragraph got no placeholder. Floating drawings are now
excluded from that test together with their contents (a text box's own paragraphs). An inline drawing
still counts: it is in the flow.

PageMap measurement keeps its issue #849 contract: a paragraph left with nothing but that line measures
as the union of its line and the drawings promoted out of it, so its fragment still encloses the box.

### Relevant code

- `Docxodus/WmlToHtmlConverter.cs` — `InsertAppropriateNonbreakingSpacesTransform`, `InFlowDescendantsAndSelf`.
- `npm/src/pagination.ts` — `positionDrawingAnchors` (marks the host), `measureRenderedSource`.

### Tests

`Docxodus.Tests/HtmlAnchorOnlyParagraphTests.cs` (placeholder for anchored, none for inline or for a
paragraph with text) and `npm/tests/anchor-only-paragraph-line.spec.ts` (paginated layout matches the
empty-paragraph case).

## Compare: Word marks moves below the paragraph level

### The corner case

Word's Compare marks moved text inside paragraphs, not only whole moved paragraphs, and it marks very short
spans. Docxodus reports a sub-paragraph move only when the moved text carries at least
`MoveMinimumWordCount` words (3 by default; issue #888), so Word reports moves that Docxodus draws as a
deletion and an insertion.

### What Word writes (shape observed in Word Compare output; content illustrative)

```xml
<!-- a single word moved from one table cell to another, rows left in place -->
<w:p><w:moveFromRangeStart w:id="1" w:name="move1" .../>
  <w:moveFrom w:id="2" ...><w:r><w:t>Subtotal</w:t></w:r></w:moveFrom>
  <w:moveFromRangeEnd w:id="1"/>
  <w:ins ...><w:r><w:t>Region</w:t></w:r></w:ins></w:p>

<!-- a list number moved together with the preceding paragraph mark: the range opens in the previous
     paragraph, whose mark is w:moveTo, and closes after "1. " in the next -->
<w:p><w:pPr><w:rPr><w:moveTo .../></w:rPr></w:pPr> … <w:moveToRangeStart w:id="5" w:name="move2" .../></w:p>
<w:p><w:pPr><w:rPr><w:ins .../></w:rPr></w:pPr>
  <w:moveTo ...><w:r><w:t xml:space="preserve">1. </w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="5"/>
  <w:ins ...><w:r><w:t>Scope</w:t></w:r></w:ins></w:p>
```

### Behavior table

| Shape | Word | Docxodus |
|---|---|---|
| A sentence of 3+ words moved within or between paragraphs | move | move (issue #888) |
| A single word moved between table cells | move (`w:moveFrom`/`w:moveTo` in the cells) | deletion + insertion |
| A list number (`1. `) carried with the previous paragraph mark | move, the range spanning the mark | deletion + insertion |
| Identical text the two sides align differently (one side keeps it in place) | insertion | insertion |

### Analysis

Word's move detection runs over its own whole-document token stream, paragraph marks included, so a short
run of tokens that left one place and reappears in another is a move however short it is, and a move
range can open in one paragraph and close in the next. Docxodus pairs moves after a block alignment: whole
blocks by the aligner, spans inside modified paragraphs by `IrRelocationPairer`, which requires
`MoveMinimumWordCount` words so that common short phrases ("of the", a list number) are not paired
across a document. Lowering `MoveMinimumWordCount` makes shorter spans pair. A move range never spans a
paragraph mark in Docxodus output.

### Relevant code

- `Docxodus/Ir/Diff/IrRelocationPairer.cs` — span pairing and boundary slides.
- `Docxodus/Ir/Diff/IrMarkupRenderer.cs` — `BuildTokenOpContent` draws a relocated span as a move.

### Tests

`Docxodus.Tests/DocxDiffTextMoveTests.cs` (`TextBelowTheMinimumWordCount_IsNotAMove`,
`TextBelowTheMinimum_IsAMove_WhenTheMinimumIsLowered`).

## Compare: a paragraph is edited in place only while its diff keeps an eighth of its text (#1739)

### The corner case

Word's Compare draws an old and a new paragraph as one edited paragraph only while its word diff keeps
about an eighth of the longer paragraph's characters. Below that it deletes the old paragraph and inserts
the new one, even when the two share a clause label and a dozen articles and prepositions. Docxodus paired
any two paragraphs that shared such words and diffed them word by word, so a document rewritten throughout
came back as thousands of short insertions and deletions threaded around the shared words.

### Minimal reproducer

```xml
<!-- original body -->
<w:p><w:r><w:t>Clause 1</w:t></w:r></w:p>
<w:p><w:r><w:t>(a) For courier by with for warehouse on supplier voucher for by ledger supplier manifest courier with.</w:t></w:r></w:p>
<w:p><w:r><w:t>Clause 2</w:t></w:r></w:p>
<!-- revised body: the middle paragraph only -->
<w:p><w:r><w:t>(a) Lease garden tenant of for utilities and utilities on fixtures notice repair fixtures by notice tenant.</w:t></w:r></w:p>
```

Word deletes the old clause and inserts the new one. Docxodus used to keep `(a) `, `for`, `on`, `by` and the
period unmarked and interleave the rest.

### Behavior table

Word 2024, Compare Documents at word level; each case is one paragraph between unchanged ones. "Kept" is the
share of the longer paragraph's characters that Word's diff leaves unmarked, spaces included (for a replaced
pair, what the obvious in-order diff would keep). LibreOffice was not measured.

| Pair | Kept | Word | Docxodus before | Docxodus after |
|---|---|---|---|---|
| 20 six-letter words, 3 kept in place | 0.18 | edited in place | edited in place | edited in place |
| 20 six-letter words, 2 kept | 0.11 | deleted + inserted | edited in place | deleted + inserted |
| 10 six-letter words, 1 kept | 0.13 | edited in place | edited in place | edited in place |
| 12 six-letter words, 1 kept | 0.11 | deleted + inserted | edited in place | deleted + inserted |
| one 12-letter word kept among 19 four-letter words | 0.14 | edited in place | edited in place | edited in place |
| 5 three-letter words kept among 15 nine-letter words | 0.14 | edited in place | edited in place | edited in place |
| 4 three-letter words kept among 16 nine-letter words | 0.11 | deleted + inserted | edited in place | deleted + inserted |
| every noun replaced, articles and prepositions where they were | 0.44 | edited in place | edited in place | edited in place |
| a rewritten clause sharing its label and scattered short words | — | deleted + inserted | edited in place | deleted + inserted |
| the same twenty words in reverse order | 0.06 | deleted + inserted | edited in place | deleted + inserted |
| 2 words, 8 appended | 0.20 | edited in place | edited in place | edited in place |
| 2 words, 16 appended | 0.11 | deleted + inserted | edited in place | edited in place |
| 30 words cut to their first 2 (the WC007 pair) | 0.07 | deleted + inserted | edited in place | deleted + inserted |
| 30 words cut to their first 4 | 0.13 | deleted + inserted | edited in place | edited in place |
| the issue's 400-clause rewrite: text-bearing `w:del` | | 428, median 239 characters | 2,233, median 28 | 462, median 235 |
| the same: revisions as Word counts them | | 161 | 4,462 | 268 |
| the 3,000-clause rewrite: text-bearing `w:del` | | 3,275, median 238 | 16,680, median 28 | 3,554, median 234 |

The story's final paragraph follows the same rule; Word then draws the deletion and the insertion inside one
paragraph, since the last paragraph mark stays.

### Analysis

Across 152 single-paragraph probes, Word's decision follows the kept share with a boundary between 0.118 and
0.129 for edits that keep their words in order. Characters count, not words: one kept 12-letter word holds
twenty short words in place, while five kept three-letter words are needed among long ones. Short words are
not discounted as such: articles and prepositions left where they were hold a paragraph whose every noun
changed, and so do four aligned "the" (a case Docxodus does not pair at all, before or after this change).

What separates a heavy edit from a rewrite is which words a diff can keep. A longest common subsequence of two
unrelated sentences threads together every chance match of a recurring short word, keeping 0.13–0.20 of the
text, and Word's own diff keeps fewer of them and replaces the paragraph. Docxodus therefore measures the kept
share with a longest-run-first match (Ratcliff/Obershelp): common prefix and suffix, then the longest common
run of words and punctuation, then the same on either side of it, each kept token counting its characters
plus one space. With a floor of one eighth it agrees with Word on 140 of the 152 probes (118 before) and
replaces 388 of the issue fixture's 400 rewritten clauses (Word replaced all 400). The disagreements sit at
the boundary, where Word's diff keeps sometimes more and sometimes less than the longest-run-first match:

- six of ten one-sentence rewrites of about sixteen words, where Word kept two shared function words and
  edited in place (share about 0.10 here);
- twelve of the fixture's two-sentence clauses (share 0.125–0.152), which Word replaced. In isolation Word
  kept one of the four highest of them in place and replaced the other three;
- a paragraph cut from 30 words to its first four (0.13), and one grown from two words to eighteen (0.11 in
  Word's count, 0.127 in this one), both replaced by Word.

A released pair must also stay released when the redline is arranged. The cross-paragraph token stream
would otherwise take released rewrites into the region of a neighbouring pair that stayed paired, or stream
a gap of rewrites on their shared clause labels, matching labels, articles and stray parentheses across
paragraph boundaries; on the fixture that interleaved 176 paragraphs. A region that still holds a pair
therefore does not take in a released rewrite, and a lone letter such as the `b` of `(b)` no longer counts
as the content word a pairless region needs to stream, any more than a number does. A pairless region whose
paragraphs share real words still streams as before: Word, too, keeps a deleted paragraph's leading word
when it reappears at the head of the next one. In regions of short one-sentence clauses Word sometimes
streams a shared label and two or three articles across rewritten clauses; Docxodus keeps those clauses
whole.

The match decides only whether two paragraphs correspond; a pair kept in place is still rendered by the
token diff. A rewrite is not matched as a moved paragraph either.

Observed in the same runs and left unchanged: in a region of several replaced paragraphs Word 2024 writes all
the deleted paragraphs before the inserted ones, where Docxodus's replace-gap arrangement writes the insertions
first; and Word deletes and inserts a one-word paragraph replaced by another word (`Two` → `Two1`), which
Docxodus keeps paired so that reviewer edits of such labels still compose in `Consolidate`.

### Relevant code

- `Docxodus/Ir/Diff/IrBlockSimilarity.cs` — `IsRewrite`, also consulted by `ResidueForcePair`.
- `Docxodus/Ir/Diff/IrBlockAligner.cs` — `ReleaseRewrites` in the gap fill, and `DetectCrossGapMoves`.
- `Docxodus/Ir/Diff/IrEditScriptBuilder.cs` (`TryBuildStoryFinalMixedRegionOp`, `TryCollectStoryFinalTail`) and
  `Docxodus/Ir/Diff/IrCrossParagraphSegmenter.cs` — released rewrites in the token stream.

### Tests

`Docxodus.Tests/Ir/Diff/IrBlockAlignerTests.cs`
(`Paragraph_stays_paired_only_while_its_diff_keeps_an_eighth_of_its_text`,
`Clause_label_and_scattered_short_words_do_not_keep_a_rewrite_paired`,
`Short_words_in_place_and_long_kept_words_keep_a_heavy_edit_paired`,
`Reversed_paragraph_is_replaced_not_moved`), `Docxodus.Tests/DocxDiffGapArrangementTests.cs`
(`InteriorRewrite_IsReplacedWhole_UnlessItKeepsAnEighthOfItsText`,
`RewrittenClauses_StayWhole_BesideAnEditedClauseOrNone`) and
`Docxodus.Tests/DocxDiffWordShapeTests.cs` (`InteriorWeakPair_IsReplacedWhole`).

## Compare: a tab or a break is whitespace to the word diff (#1759)

### The corner case

Word's Compare treats a tab (`w:tab`) or a break (`w:br` of any type, or `w:cr`) in a paragraph the way it
treats a space. It never keeps one unmarked on its own between changed words, and it keeps one that both
versions share at the edge of a changed span. Docxodus grouped tabs and breaks with note references and
images, whose keys cannot tell one occurrence from another. Any paragraph holding a tab or break therefore
took the diff in which spaces anchor too, so a replaced phrase came out as one-word deletions and insertions
alternating around kept spaces. The rewrite test (#1739) also skipped such paragraphs, so a clause laid out as
tab, label, tab, text stayed paired and was diffed word by word.

### Minimal reproducer

```xml
<!-- original -->
<w:p><w:r><w:tab/></w:r><w:r><w:t>Every harbor pilot logs tide charts before noon.</w:t></w:r></w:p>
<!-- revised -->
<w:p><w:r><w:tab/></w:r><w:r><w:t>Every harbor pilot checks wind gauges and buoy lamps before noon.</w:t></w:r></w:p>
```

Word deletes `logs tide charts` and inserts `checks wind gauges and buoy lamps`. Docxodus wrote six
deletions and seven insertions, keeping the spaces between the changed words.

### Behavior table

Word 2024, Compare Documents at word level, one paragraph per document unless noted. A span is a run of
inserted or deleted text as the redline shows it. LibreOffice was not measured.

| Pair | Word | Docxodus before | Docxodus after |
|---|---|---|---|
| phrase replaced, no tab (control) | 1 deleted, 1 inserted span | same | same |
| the same after a leading tab, before a trailing tab, or after a leading line break | 1 deleted, 1 inserted span | 6 deleted, 7 inserted one-word spans | 1 deleted, 1 inserted span |
| four words replaced around a tab, line break, `w:cr`, page or column break | 1 deleted, 1 inserted span, the tab or break inside each | 2 deleted, 2 inserted spans, the tab or break kept between them | as Word |
| tab, `(3)`, tab, clause text, rewritten between unchanged paragraphs | old paragraph deleted, new one inserted | one paragraph of 60 deletions and 61 insertions | as Word |
| the same clause as `(3) ` and text in one run (control) | old paragraph deleted, new one inserted | same | same |
| `Crate`, tab, middle column, tab, `12 kg`, middle column replaced | both tabs kept | both tabs kept | both tabs kept |
| tab, then `Ropes, nets and hooks are stowed.` → `Sails, oars and cleats are stowed.` | `Ropes, nets` and `hooks` replaced, the comma with them | the comma kept between one-word spans | as Word, and as the same sentence without the tab |
| a space replaced by a tab; a tab inserted before a space | space deleted, tab inserted; tab inserted | same | same |
| a paragraph of two tabs cut to one | 1 tab deleted | same | same |

### Analysis

The token differ anchors a paragraph's diff on its words and punctuation, never on whitespace, because two
unrelated phrases share many spaces and matching them threads one phrase through the other. A paragraph with
a note reference, image, opaque inline or text box falls back to anchoring on every token, whitespace
included, so that one of several identical objects is paired by its surroundings. Tabs and breaks fell into
that fallback, although a tab, like a space, has no identity to mispair. They are now connective whitespace,
like spaces, everywhere the comparison draws that line: the token differ's anchors and kept edges, and the
split segmenter's re-pairing of whitespace at a segment boundary. The rewrite test measures a tabbed paragraph
by its text, a tab or break counting as a space would. The rule that keeps a lone shared punctuation mark out
of the unchanged text (decoded from the same compare) applies only to plain text, since dropping an anchor
inside a field or hyperlink would split its plumbing between the two sides; a tab or break is a leaf of its
run, so a paragraph holding one now counts as plain text there too (`IrCrossParagraphSegmenter.IsPlainText`).
The cross-paragraph token stream still takes only paragraphs of text runs alone. Note references, images, text boxes and other objects
keep the fallback and keep their pairing. `w:ptab` is read as an opaque inline and stays an object.

### Relevant code

- `Docxodus/Ir/Diff/IrDiffToken.cs` — `IsObject` and `IsConnective`, the one definition every pass reads.
- `Docxodus/Ir/Diff/IrTokenDiffer.cs` — `AnchoredSpans` (all-token fallback only for objects), `EmitSegment`.
- `Docxodus/Ir/Diff/IrBlockSimilarity.cs` — `HasOnlyTextTokens`, read by `IsRewrite`.
- `Docxodus/Ir/Diff/IrCrossParagraphSegmenter.cs` — `IsPlainText`, the lone-punctuation precondition that
  `IrEditScriptBuilder.PlainTextPair` and the split segmenter read; `IsStreamable` builds on it.

### Tests

`Docxodus.Tests/Ir/Diff/IrTokenDifferTests.cs` (`Tab_or_break_leaves_a_replaced_phrase_one_deletion_and_one_insertion`,
`Tab_or_break_between_changed_words_does_not_anchor`, `Shared_tabs_at_the_edges_of_a_changed_column_are_kept`,
`A_tab_that_is_the_edit_stays_visible`, `Note_reference_still_pairs_in_full_context`),
`Docxodus.Tests/Ir/Diff/IrBlockAlignerTests.cs` (`Rewrite_with_a_tab_or_break_is_replaced_like_plain_text`) and
`Docxodus.Tests/DocxDiffTabBreakTests.cs`.

## Compare: a picture's non-visual id renumbered with its drawing id

### The corner case

In one real Word document, after a figure was removed, the picture after it had its `wp:docPr/@id` and its own
`pic:cNvPr/@id` one lower together; this was not reproduced in a controlled Word session. The canonical drawing
form (`IrHasher`) ignored `wp:docPr/@id` but kept `pic:cNvPr/@id`, so an unchanged picture after the removed figure
hashed as a different picture, and the redline deleted and reinserted it.

### Minimal reproducer

```xml
<!-- original -->
<w:p><w:r><w:drawing><wp:inline>…<wp:docPr id="2" name="Picture"/>…<pic:pic>
  <pic:nvPicPr><pic:cNvPr id="2" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr>
  <pic:blipFill><a:blip r:embed="rIdB"/>…</pic:blipFill>…</pic:pic>…</wp:inline></w:drawing></w:r></w:p>
<!-- revised: the same paragraph and image part, with id="1" on both wp:docPr and pic:cNvPr -->
```

### Behavior table

| Consumer | The same picture, both ids renumbered |
|---|---|
| Word, saving a document after a figure is removed | renumbers `wp:docPr/@id` and `pic:cNvPr/@id` together: observed in one real report, not reproduced in a controlled session |
| Word Compare | not verified |
| LibreOffice | not verified |
| Docxodus before | picture deleted and reinserted |
| Docxodus after | picture unchanged |

### Analysis

`pic:cNvPr/@id` numbers the picture inside its graphic, a separate id space from `wp:docPr/@id` (see "Drawings
from both compared documents share one set of drawing ids"). In that document it was rewritten when the drawings
were renumbered, so it carries no content, and the canonical form now drops it next to the `wp:docPr/@id` rule.
The picture's name, its image part and the rest of the drawing still tell two pictures apart.

### Relevant code

- `Docxodus/Ir/IrHasher.cs` — `ShouldStripAttribute`.

### Tests

`Docxodus.Tests/Ir/IrHasherTests.cs` (`Canonicalize_PicCNvPrId_Stripped`) and `Docxodus.Tests/DocxDiffDrawingIdTests.cs`
(`Compare_PictureWithARenumberedNonVisualId_IsUnchanged`). The IR snapshots of `HC042-Image-Png` and `DB007-Notes`
change in the `drawingDigest` and `contentHash` of their picture blocks.

## Compare: rejecting a moved and edited paragraph (#1716)

### The corner case

Word rejects a move by carrying the destination's moved text back to the source; it does not restore what
`w:moveFrom` holds. A redline whose `w:moveFrom` holds the complete original paragraph and whose `w:moveTo`
holds the complete revised one therefore rejects, in Word, to the revised paragraph in the original's place.
Word pairs a name's move ranges in order, the k-th source range with the k-th destination range, and it
replaces the whole content of a source range, so a deletion inside a source range is lost too.

### Minimal XML reproducer

Original: `Alpha` / `THIRD. Maintenance. The tenant keeps the premises in good condition.` / `Omega`.
Revised: `Alpha` / `Omega` / `FIFTH. Maintenance. …`. What Docxodus wrote before the fix:

```xml
<w:p><w:moveFromRangeStart w:id="1" w:name="move1" .../>
  <w:moveFrom ...><w:r><w:t>THIRD. Maintenance. …</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="1"/></w:p>
<w:p><w:r><w:t>Omega</w:t></w:r></w:p>
<w:p><w:moveToRangeStart w:id="4" w:name="move1" .../>
  <w:moveTo ...><w:r><w:t>FIFTH. Maintenance. …</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="4"/></w:p>
```

What it writes now: only the shared text moves, and the edit sits outside every range.

```xml
<w:p><w:del ...><w:r><w:delText>THIRD</w:delText></w:r></w:del>
  <w:moveFromRangeStart w:id="1" w:name="move1" .../>
  <w:moveFrom ...><w:r><w:t>. Maintenance. …</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="1"/></w:p>
<w:p><w:ins ...><w:r><w:t>FIFTH</w:t></w:r></w:ins>
  <w:moveToRangeStart w:id="4" w:name="move1" .../>
  <w:moveTo ...><w:r><w:t>. Maintenance. …</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="4"/></w:p>
```

### Behavior table

Hand-written redlines of one moved paragraph, opened in Word 2024 (16.0.20326) and resolved with
`Revisions.RejectAll` / `AcceptAll`. Accept All gave the revised document for every shape.

| Shape | Word Reject All | Docxodus `RevisionProcessor` reject | LibreOffice |
|---|---|---|---|
| Complete old text in `w:moveFrom`, complete new text in `w:moveTo` | the revised wording at the source | the original | not adjudicated |
| The same, the destination run bold (a format-only change) with no `w:rPrChange` | the moved text stays bold | the original | not adjudicated |
| The destination run bold, with `w:rPrChange` recording the old formatting | the original | the original | not adjudicated |
| Shared text moved; edit `w:del` at the source and `w:ins` at the destination, outside the ranges, one range per stretch | the original | the original | not adjudicated |
| The same, but one range per side with the `w:del`/`w:ins` inside it | the deleted word is lost | the original | not adjudicated |
| One range per stretch under one `w:name`, or a name per stretch; stretches adjacent on one side | the original | the original | not adjudicated |
| A pure insertion: one source range, two destination ranges under one name | the first stretch is lost | the original | not adjudicated |
| A pure deletion: two source ranges, one destination range | the text is duplicated | the original | not adjudicated |
| An edit inside a hyperlink, the move ranges inside the link | the deleted word is lost | the original | not adjudicated |
| An edit inside a hyperlink, ranges at paragraph level and the link split at them | the original | the original, but as three links | not adjudicated |
| An edit inside a hyperlink, the whole link deleted at the source and inserted at the destination, ranges around the text outside it | the original; Word leaves an empty `w:hyperlink` shell where it removed a link | the original | not adjudicated |
| The destination centred with or without `w:pPrChange` | the original (paragraph properties stay with the source) | the original | not adjudicated |

Word's own Compare of the same pair writes this shape. For the #1714 fixture it moves
` Upkeep. The lessee looks after the flat …` and inserts `FIFTH.` beside the destination range.

### Analysis

A move is one piece of content in two places, so Word keeps one copy of it, the destination's, and rejects
by moving that copy back, range for range. The redline must therefore hold the same moved text in both
halves, in the same number of ranges, and express the edit as ordinary revisions outside the ranges: a
deletion at the source, an insertion at the destination. A deletion is never placed at the destination,
where a consumer that rejects it on its own leaves the old text behind (#359).

### Docxodus code

- `Docxodus/Ir/Diff/IrMarkupRenderer.cs` — `EditedMoveContent` draws both halves from the pair's token diff;
  `RenderState.IndexEditedMoves` lets either half find the other. Shared text is cut at hyperlink edges and a
  hyperlink that holds an edit is all edit, so no range sits inside a link and the link stays whole on accept
  and reject.

### Tests

`IrMarkupRendererTests.Render_moved_and_edited_paragraph_moves_the_same_text_in_each_range_pair`,
`Render_moved_format_change_is_the_destination_rPrChange`,
`Render_moved_and_edited_hyperlink_keeps_its_move_ranges_at_paragraph_level`,
`Session_resolves_a_moved_and_edited_paragraph_as_one_move_beside_its_edit`, and
`IrCompositeMoveTests.Single_reviewer_moved_and_edited_paragraph_moves_the_same_text_in_both_halves`.

## Tables: a negative `w:tblInd` pulls an over-wide table into the left margin

Word indents a table wider than the text column by a negative amount so it spreads across both
margins (issue #827):

```xml
<w:tblPr>
  <w:tblW w:w="15000" w:type="dxa"/>
  <w:tblInd w:w="-725" w:type="dxa"/>
</w:tblPr>
```

On US Letter landscape with 1" margins the text column is 12960 twips, so this 750pt table starts
36.25pt left of the column and ends inside the right margin.

| Renderer | Result |
|---|---|
| Word | Table starts 36.25pt left of the text column; fully visible, clipped only at the paper edge |
| Docxodus (before) | `margin-left: 0`; paginated content box clipped the right-hand overhang |
| Docxodus (after) | `margin-left: -36.25pt`; content box clips vertically only |

The clamp to `0` came from the upstream OpenXmlPowerTools converter, not a Docxodus decision.
The paginated content area now uses `overflow-x: visible; overflow-y: clip` — `hidden` on one
axis would force the other to `auto` and clip it anyway. The page box still clips at the paper.

`w:tblInd` is relative to the **leading** edge of the table. For a right-to-left table
(`w:bidiVisual`), the same value must become `margin-right: -36.25pt`; always setting
`margin-left` leaves its right edge at the text column. See the
[OOXML table indentation definition](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.tableindentation).
The browser regression covers both directions and zoom levels, row-split tables with horizontal
merges, actual clipping at the paper edges and body bottom, and PageMap geometry.

- Code: `Docxodus/WmlToHtmlConverter.cs` (`tblInd` in the table style; `.page-content` CSS),
  `npm/src/pagination.ts` (content area).
- Tests: `HCO099_TableIndent_UsesLeadingMargin`,
  `npm/tests/pagination-negative-table-indent.spec.ts`.

## Tables: where the first cell's text starts (issue #1219)

Three rules decide how far right of the indent a table's first cell text starts. They were measured in
PDFs exported by Word for the web (File > Export > Download as PDF, October 23, 2026; no build reported)
from authored one-cell tables, US Letter with 72pt margins and 1pt (`w:sz="8"`) borders:

1. **A cell margin no one states is zero.** With no `w:tcMar`, no `w:tblCellMar` and no table style,
   the text sits just inside the border. The 108-twip (5.4pt) margin a new Word table shows comes from
   the document's default table style ("Normal Table", `w:default="1"`), which also formats every
   table that names no style.
2. **Mode 15 puts the table at the indent.** In compatibility mode 15 the leading border's outer edge
   is at the indent (`w:tblInd`, zero when absent), and the text follows at the cell margin, counted
   from the border's centre line.
3. **Before mode 15 the text goes to the indent.** In modes 14 and 12, and when the settings state no
   mode at all, Word pulls a top-level, start-aligned table out by its first cell's own left margin, so
   that cell's text starts exactly at the indent. It does this whenever the table states `w:tblInd`, or
   the table style governing it (its own or the default one) states an indent or cell margins. A table
   with none of these has its leading border centred on the indent. A centred table and a nested
   table are placed as in mode 15, and a first row that starts with `w:gridBefore`, or a 100%-wide
   table, is still pulled.

```xml
<w:settings><w:compat><w:compatSetting w:name="compatibilityMode"
  w:uri="http://schemas.microsoft.com/office/word" w:val="14"/></w:compat></w:settings>
<w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:tblInd w:w="0" w:type="dxa"/>
  <w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>
```

First-cell text start, in points right of the body text edge (Word's PDF positions sit on a 0.5pt
grid). Docxodus is the HTML converter's output laid out by Chromium, the engine behind the paginated
view and the PDF export:

| Table | Word, mode 15 | Word, mode 14/12/none | Docxodus before | Docxodus after, 15 | Docxodus after, 14/12/none |
|---|---:|---:|---:|---:|---:|
| no indent, 108-twip margins | 6.0 | 5.5 | 6.1 | 6.1 | 5.7 |
| `tblInd` 0, 108 | 6.0 | 0.0 | 6.1 | 6.1 | 0.3 |
| `tblInd` 720, 108 | 42.0 | 36.0 | 42.1 | 42.1 | 36.2 |
| `tblInd` -720, 108 | -30.0 | -36.0 | -29.9 | -29.9 | -35.8 |
| no indent, margins 0 | 1.0 | 0.5 | 0.8 | 0.8 | 0.3 |
| no indent, no margins, no table style | 1.0 | 0.5 | 6.1 | 0.8 | 0.3 |
| `tblInd` 0, first cell `tcMar` 288 | 15.0 | 0.0 | 15.1 | 15.1 | 0.3 |
| table style with `tblInd` 0 and 108 | 6.0 | 0.0 | 6.1 | 6.1 | 0.3 |
| names no style; default style has 108 and `tblInd` 0 | 6.0 | 0.0 | 6.1 | 6.1 | 0.3 |
| names no style; default style has 108 only | — | 0.0 | 6.1 | — | 0.3 |
| 3pt border, no indent, 108 | 7.0 | 5.5 | 8.4 | 8.4 | 6.9 |
| 3pt border, `tblInd` 0, margins 0 | 3.0 | 0.0 | 3.0 | 3.0 | 1.5 |
| named style with no indent and no margins | 1.0 | 0.5 | 6.1 | 0.8 | 0.3 |
| default style; first row `w:gridBefore` 1000 twips | — | 0.0 | — | — | 0.3 |
| default style; `w:tblW` 5000 pct (100%) | — | 0.0 | — | — | 0.3 |
| default style; nested table, from the outer cell's text | — | 6.0 | — | — | 6.4 |
| default style; `w:jc="center"` 250pt table, from the margin | — | 114.6 | — | — | (centred, not pulled) |

The PDFs' vector borders confirm rule 2's geometry: with a 3pt border the mode 15 table's left border
spans 72.0–75.0pt (outer edge at the margin) and the mode 14 table's 70.5–73.5pt (centred on it).

**Docxodus.** `ResolveTableIndentInputs` runs before formatting assembly, while `w:tblStyle` is still
there. A table that names no style, or names one the document does not define, gets the default table
style's `w:tblInd` and side cell margins wherever it states none. Before mode 15 the pass also records
whether the table is pulled out to its text or only centres its border. It does this only for
top-level tables aligned at the start; end-aligned tables are left alone too, though Word's handling of
them is unmeasured. A document with no settings part at all is treated like one whose settings state
no mode, which is also unmeasured.

The rows from "named style" down were captured on October 23, 2026 from six further fixtures
(`i1219b-*`). In the centred row, a pulled table would put its text at about 109pt. `CellMarginTwips` is the one margin lookup (cell, then table, then zero); the
cell padding and the tab-stop wrap width both use it. `ProcessTable` moves the table edge out by the
first cell's margin and half its leading border, in the table's leading direction; a floating table
(`w:tblpPr`) is placed by its own properties and is left alone. The 5.4pt padding the converter used to
give every cell is gone.

**Remaining difference.** Word measures a cell margin from the border's centre line and never lets text
start under the border; CSS pads from the border's inner edge. With a 1pt border that leaves Docxodus's
text about 0.25pt right of Word's in every mode; with a 3pt border, about 1.5pt.

- Code: `Docxodus/WmlToHtmlConverter.cs` (`ResolveTableIndentInputs`, `CellMarginTwips`,
  `ProcessTable`).
- Tests: `TableHorizontalPlacementTests`, `npm/tests/export-table-indent.spec.ts`; bench cases
  `tables-cell-margin-*`, `tables-indent-mode-*` and `tables-legacy-*` (core-v65).

The October 25 review re-exported the exact six legacy benchmark inputs through Word and retained
complete token inventories alongside their horizontal marker origins. A `gridBefore` control exposed
an additional width error: the HTML column group included a leading column omitted by every row,
so CSS applied that column's width to the first actual cell and split `BravoCell` and `gridBefore.`.
The column group now skips only a grid prefix omitted by all of the table's own rows. Nested rows
use their own grid, rows wrapped in content controls still count, and a column used by another row
is retained. The first-cell indent lookup also follows cells inside content controls. The correction checks
resolved alignment after formatting assembly, so a centred or right-aligned table inherits the
same placement whether alignment is stated directly or through its table style.

The original nested CI input has two SDK property-order findings and requests Liberation Serif,
which Word substitutes. Its untouched native capture remains an ineligible diagnostic. Two SDK-valid
controls, one preserving its requested font and one declaring Times New Roman, confirm the same
left-cell origins (73.025pt outer, 73.775pt inner). The old renderer adds 5.4pt at each level.
Whole-table automatic column allocation and the existing vertical offsets are separately retained
in the benchmark evidence; matching these horizontal margins does not establish a full Word score.

## `w:rtl` and `w:bidiVisual` are on/off values, and Google Docs writes them switched off

Both are `ST_OnOff` properties. Google Docs' `.docx` export writes the run-level one, switched off, on almost
every run (issue #1011):

```xml
<w:p>
  <w:r>
    <w:rPr><w:rtl w:val="0"/></w:rPr>
    <w:t>2026. 10. 07.</w:t>
  </w:r>
</w:p>
```

| Renderer | Result |
|---|---|
| Word | Left-to-right run: `2026. 10. 07.` |
| Docxodus (before) | Run wrapped in RLM marks (U+200F); the browser displays roughly `.07 .10 .2026` |
| Docxodus (after) | No directional marks, the same as with no `w:rtl` |

The converter tested only whether `w:rtl` (and, for tables, `w:bidiVisual`) was present. `w:val` values `0`,
`false` and `off` switch the property off; a missing `w:val` means on. Strongly left-to-right text such as
Hangul hid the defect in most runs. It showed wherever a run started or ended with digits or punctuation,
which the bidi algorithm placed by the surrounding RLM marks.

- Code: `Docxodus/WmlToHtmlConverter.cs`: `DetermineRunMarks`, `ProcessTable`,
  `ReverseTableBordersForRtlTables`, all reading through `IsOnOffPropertyEnabled`.
- Tests: `Docxodus.Tests/WmlToHtmlOnOffDirectionTests.cs`.

## Long text after a right tab must remain wrappable (#1488)

With 12 pt Liberation Serif, a Letter page and one-inch margins, this paragraph loses
most of its following text on main `b3d6de06`. Expand the final `w:t` to eighteen
numbered sentences, ending in `TAIL COMPLETE`:

```xml
<w:p>
  <w:pPr><w:tabs><w:tab w:val="right" w:pos="8640"/></w:tabs></w:pPr>
  <w:r><w:t>Item</w:t></w:r><w:r><w:tab/></w:r>
  <w:r><w:t>Wren01 The eastern store keeps every copper token beside the window.
    ... Wren18 The eastern store keeps every copper token beside the window. TAIL COMPLETE</w:t></w:r>
</w:p>
```

The input packages are original, SDK-valid fixtures. The comparison uses LibreOffice
25.8.7.3 and the public `renderDocxArtifacts` HTML/PDF API, with installed Liberation
Serif; no fresh Word capture or exact visual equivalence is claimed.

| Case | LibreOffice | Docxodus before |
|---|---|---|
| Long right-tab tail, separate or mixed run | All words wrap within the page | A roughly 12,080 px atomic segment loses the tail while reporting complete export |
| Larger following font or expanded character spacing | Complete, wrapped text | The width reservation ignores following-run font properties or character spacing |
| Short wide-glyph tail | Complete text | Estimated glyph widths can leave words beyond the text column |
| Same tail in a VML rectangle textbox | Complete text inside the box | The width lookup recognizes `v:shape` but misses the supported `v:rect` alias |
| Wrapped title followed by a nearly full-width tail | Complete text on one page | The clipped prefix collapses to a few pixels; its resulting height makes export fail |
| Left/center, short-tail, long-prefix and long-both controls | Complete text | Complete text |

`CalculateSpanWidthTransform` now measures the following runs' own resolved fonts and
properties. `CalcWidthOfRunInTwips` includes character spacing. If a following stretch
exceeds both the text column and its authored stop, the existing run-aware path keeps
the paragraph fragmentable instead of building an unbounded atomic row. Deliberate
overhanging stops retain their existing treatment.

The browser remains the authority on actual glyph width: a short following flex item
can shrink and wrap. In `WrappedSegment`, the title keeps its minimum word width and
the row can wrap, so an underestimated tail cannot squeeze the clipped title to zero.
The textbox width helper uses the same `IsVmlShape` predicate as textbox rendering.
Regression coverage includes text extraction, actual word bounds, a multi-page tail,
and the fitting title/page-number controls.

## A right tab stop inside the right indent: the page number reaches the stop

Table-of-contents and index entries often set a right indent, so long titles wrap short of the
page-number column, while the right leader tab sits at the column edge (issue #1275):

```xml
<w:p>
  <w:pPr>
    <w:tabs><w:tab w:val="left" w:pos="1296"/><w:tab w:val="right" w:leader="dot" w:pos="9360"/></w:tabs>
    <w:ind w:left="1296" w:right="864" w:hanging="648"/>
  </w:pPr>
  <w:r><w:t>2.1.</w:t></w:r><w:r><w:tab/></w:r>
  <w:r><w:t>Quarry Access Roads</w:t></w:r>
  <w:r><w:tab/><w:t>3</w:t></w:r>
</w:p>
```

On a Letter page with one-inch margins the column is 9360 twips, so the line ends at 8496 twips but
the stop is at 9360. The same entry with an empty `w:bookmarkStart`/`w:bookmarkEnd` pair, a
`w:noBreakHyphen` run after the title, or `w:u`/`w:strike` on the tab runs should lay out the same way.

| Renderer | Result |
|---|---|
| LibreOffice 25.8.7.3 (PDF export) | Every entry on one line, page number ending at 540pt (the stop) in all five variants, with and without `w:right` |
| Word | Not measured |
| Docxodus (before) | With `w:right`: every entry on two lines. With a bookmark, non-breaking hyphen, underline or strike: the right tab used a fixed server-measured width, so the number ended short of the stop |
| Docxodus (after) | Every entry on one line; page number ends on the stop (624px in a 6.5in column) |

The stop can also lie past the column edge. LibreOffice keeps the entry on one line and ends the
number on the stop, in the page margin. With the stop at 10000 twips, the number ends at 572.1pt
(72 + 500pt), with or without `w:right="864"`; at 9800 it ends at 562.1pt. Docxodus before the fix
put these entries on two lines, with or without the right indent. After it, they stay on one line
and the number ends at 666.7px, the stop. A stop past the paper's edge (12000 twips, 672pt on a
612pt page) was not compared: LibreOffice runs the leader to the paper edge and the number does not
appear in its PDF.

Two separate causes:

- The right-tab segment is an `inline-flex` box whose width runs from its start to the stop, so it
  is 864 twips wider than what is left of the line. The browser moved it onto its own line. The tab
  pass now records how far the segment passes the line end (`pt:TabOverhang`): into the right indent,
  and past the column edge when the stop is there. The segment gets a matching negative
  `margin-right`, which lets it fit on the line while it keeps its full width.
- `ConvertAlignedTabRuns` accepted only runs that contain `w:rPr`, `w:t` and `w:tab`, and
  `CanFlexTabRun` rejected underline and strike. Every other paragraph fell back to the fixed-width
  tab. Bookmarks render as empty anchors and a non-breaking hyphen as text, so both now stay on the
  flex path. A bookmark that opens a rendered annotation range still falls back, as an annotation
  range that is already open does. Underline and strike were rejected, but CSS text decoration
  does not paint an empty tab box on either path, so the rejection cost alignment and bought no
  decoration. LibreOffice does draw the underline (and the strike) across an underlined (or struck)
  tab. Since issue #1285 the tab box draws them too, as borders of empty blocks inside it.
- A bookmark inside a `w:hyperlink` rendered as an `<a id>` inside the link's `<a href>`. HTML
  forbids nested links, so the browser's parser closed the link at the bookmark and left the label,
  title and number outside it, off their stops (issue #1285). Inside a link the bookmark target is
  now an empty `<span id>`.

- Code: `Docxodus/WmlToHtmlConverter.cs`: `CalculateSpanWidthTransform` (right-tab branch),
  `ConvertAlignedTabRuns`, `CanFlexTabRun`.
- Tests: `Docxodus.Tests/RightTabLeaderLineTests.cs`, `npm/tests/right-tab-leader-lines.spec.ts`.

## Leader lines with field page numbers, wrapping titles, and a second stop in the indent (issue #1285)

Three more shapes of the entry above (left stop at 1296, `w:ind w:left="1296" w:right="864"
w:hanging="648"`, Letter page, one-inch margins, so the line ends at 8496 twips):

- The page number is a `PAGEREF` complex field (`w:fldChar` begin, `w:instrText`, separate, result,
  end), as in every Word-built table of contents.
- The title runs past the line end and wraps, so the page number belongs on its last line.
- A first right stop at 8800 lies inside the right indent, and a second stop follows it: a right stop
  at 9360 or a left stop at 8900.

| Shape | LibreOffice 25.8.7.3 | Docxodus (before) | Docxodus (after) |
|---|---|---|---|
| `PAGEREF` number | One line, number ending on the stop (540pt) | Fixed server-estimated tab: number on the next line (with `w:right`), or ending at 609.5px and 617px instead of 624px (without) | One line, number ending at 624px |
| Wrapping title | Title on two lines, number at the end of line 2 on the stop (540.1pt), leader from the title's last word | Number on a third line, at 528–544px | Title on two lines, number at the end of line 2 ending at 624px, leader from the last word |
| Right 8800, then right 9360 | One line: "12" ends at 512pt (8800), "34" at 540.1pt (9360) | Both numbers on line 2, at 86–160px | One line: "12" ends at 586.7px, "34" at 624px |
| Right 8800, then left 8900 | One line: "A" starts at 517.1pt (8900) | Line 2 | One line: "A" starts at 593.3px |
| Word | Not measured | | |

LibreOffice keeps text after the left stop at 8900 on the line only while it fits before the column
edge (9360); a wider word moves to the next line, behind a leader. Forcing a 24-word suffix into the
nowrap tail extended it beyond the page; only seven words fit within the column. The tab-width pass
now identifies overflowing text after that final left tab and keeps the paragraph on its ordinary
wrapping path. All 24 words then stay in the column. The preceding number retains the ordinary path's
different placement from LibreOffice, visible in the benchmark captures. Word is unmeasured.

Causes and fixes, all in `Docxodus/WmlToHtmlConverter.cs`:

- `ConvertAlignedTabRuns` refused every run that held a `w:fldChar` or `w:instrText`, so every field
  paragraph used the fixed tab widths. Those runs draw nothing, so they now stay on the flex path. A
  stretch converts its fields on its own, so a field open across a tab is cut in two; a `HYPERLINK`
  (rendered as one link) or a `PAGE`/`NUMPAGES` marker cut that way keeps the old path, as does a form
  field, whose begin carries form data.
- `CalculateSpanWidthTransform` marked any tab whose pen was past the line end as following wrapped
  text (issue #891). After a right stretch ends on a stop inside the indent, the pen is past the line
  end without any wrap; the pass now allows the pen to reach the furthest such stop. In
  `ConvertAlignedTabRuns`, the segment that ends there hands its overhang back with a negative
  `margin-right`, which would also pull everything after it left by that much. So what follows goes in
  one nowrap, content-wide box whose left margin undoes the overhang and whose `-100%` right margin
  takes it off the line (a zero-width box let a `pre-wrap` run wrap inside it in the paginated view).
- A right tab after wrapped text kept the fixed path, sized from an estimate of where the last line
  ends. When the wrapped text began at the left indent, where its later lines also begin, the pass
  records the stop's distance from that indent (`pt:TabWrappedSegmentWidth`). The segment then spans
  from the indent to the stop: the text wraps inside it at the line end, `align-items: last baseline`
  puts the number on the text's last line, and the tab, which takes no room after the last word,
  draws a leader as wide as the segment, clipped (`overflow-x: clip`) where the number begins.
  Wrapped text that began elsewhere keeps the fixed path.

- Tests: `Docxodus.Tests/RightTabLeaderLineTests.cs`, `npm/tests/right-tab-leader-lines.spec.ts`.

## Which stop a tab reaches depends on the real width of the text before it

A tab goes to the first stop past the end of the text before it, and centered, right and decimal stops place the text
after it by its width. The converter estimates text widths, so a text could end on the other side of a
stop, and aligned text landed beside its stop. On pages, `npm/src/tab-stops.ts` now measures the browser's own text and
sets every tab from that. Places in points from the margin, Liberation Serif 12pt, LibreOffice 24.2; Word was not measured:

| Case | LibreOffice | Docxodus before | Docxodus after |
|---|---|---|---|
| `Commencement date`, then two automatic stops (every 36pt) | 108.1, 144.1 | 144.0, 180.0 | 108.0, 144.0 |
| Center stop at 234 and right stop at 468: middle of the first text, end of the second | 234.1, 468.1 | 218.8, 439.5 | 234.0, 468.0 |
| Stop at 200 after a sentence that wrapped to a second line | 200.1 | 60.7 | 200.0 |
| Own left stop at 380 in a right indent that starts at 360 | 380.1 | 0, on the next line | 379.9 |
| Decimal stop at 300: where `12` ends in `12%` | 300.1 | 261.6 | 300.0 |
| Table cell whose only stop is decimal, at 70, and no tab: where `120` ends in `120.25` | 70.1 | 18.0 | 70.0 |

The rules, for paragraphs that run from left to right:

- After the paragraph's own stops come the automatic ones (`w:defaultTabStop`), counted from the margin. A left indent is a stop too.
- An own stop in the right indent is used, and the rest of that line goes on to the end of the column. An automatic stop
  there is not: the tab starts the next line, as does a tab after which no stop is left.
- A decimal stop aligns a text at its first point, or else where its first number ends. A text without a number ends at
  the stop. Digits that would pass the end of the line move the text left.
- Centered text stays inside the column. LibreOffice lets a very long one run off the paper.
- A tab whose following word does not fit stays on its line and the word wraps. LibreOffice takes the tab along, which
  leaves an empty line when the word is alone.
- A positional tab (`w:ptab`) goes to the start, middle or end of the column (`w:relativeTo="margin"`) or of the paragraph
  between its indents (`"indent"`), whatever the stops are (ECMA-376 Part 1, 17.3.3.23). LibreOffice 24.2 treats one in the
  body as an ordinary tab.

Paragraphs for the differences from LibreOffice above, on a page whose text column is 468pt wide:

```xml
<!-- A stop past the right indent: both use it. Docxodus then wraps at the margin, and LibreOffice runs past it. -->
<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="7600"/></w:tabs><w:ind w:right="2160"/></w:pPr>
  <w:r><w:t>Term</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>sixty months from signing</w:t></w:r></w:p>
<!-- A centered text wider than its place: LibreOffice runs past the margin, Docxodus keeps it in the column. -->
<w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="8600"/></w:tabs></w:pPr>
  <w:r><w:tab/></w:r><w:r><w:t>Schedule of equipment</w:t></w:r></w:p>
<!-- A word that does not fit after its tab: LibreOffice wraps the tab too and leaves an empty line, Docxodus wraps only the word. -->
<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="9000"/></w:tabs></w:pPr>
  <w:r><w:t>Notice</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>Acknowledgement</w:t></w:r></w:p>
<!-- A positional tab: LibreOffice goes to the next stop, Docxodus to the right margin. -->
<w:p><w:r><w:t>Lease</w:t></w:r><w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r><w:r><w:t>Draft</w:t></w:r></w:p>
```

Not covered: right-to-left paragraphs, the continuous (unpaged) view, which keeps the estimate, and a decimal comma, which
Word reads from the system's regional settings.

- Code: `npm/src/tab-stops.ts`, and `TabStops` in `Docxodus/WmlToHtmlConverter.cs`, which states each paragraph's stops on
  `data-docx-tab-stops`.
- Tests: `npm/tests/tab-stops.spec.ts`, `export-tab-stops.spec.ts`, `editor-tab-stops.spec.ts`,
  `Docxodus.Tests/StatedTabStopTests.cs`.

## `w:defaultTabStop` of 0 or a few twips: automatic stops past the pen, and none at 0 (issue #1269)

Automatic tab stops are the interval multiples that follow the paragraph's last custom stop.
ECMA-376 Part 1 §17.15.1.25 calls `w:defaultTabStop` "the multiplier to generate automatic tab
stops", says that if it is omitted "automatic tab stops should be generated at 720 twentieths of a
point (0.5") intervals across the displayed page", and types `w:val` as `ST_TwipsMeasure`, so 0 is
schema-valid. Microsoft's implementer notes (MS-OI29500 revision 25.0, 18 August 2026, §2.1.399)
add only: "Word defines the values of this attribute with the XML Schema short datatype, with a
minimum value of 0." Neither document says how a zero interval lays out.

```xml
<!-- settings.xml: 12, or 0 -->
<w:defaultTabStop w:val="12"/>
<!-- document.xml: no w:tabs, no indent -->
<w:p>
  <w:r><w:t>Observatory inventory</w:t></w:r><w:r><w:tab/></w:r>
  <w:r><w:t>North</w:t></w:r><w:r><w:tab/></w:r>
  <w:r><w:t>East</w:t></w:r><w:r><w:tab/></w:r>
  <w:r><w:t>South</w:t></w:r><w:r><w:t>Copper lens</w:t></w:r>
</w:p>
```

Positions are each word's left edge on the PDF page (left margin at 72pt), from the issue's three
inputs. "inventory" ends at 179.99pt in Word and 180.34pt in LibreOffice.

| Renderer | `w:val="12"` | `w:val="0"` | `w:val="720"` (control) |
|---|---|---|---|
| Word for the web (Download as PDF; Times New Roman substituted for the requested font, metric-compatible) | North 180.58, East 208.85, South 229.85: each tab advances to the next 12-twip multiple, under 0.6pt | North 180.33, East 208.33, South 229.10: each tab advances nothing (0.34/0.02/0.20pt residue, within Word's positioning grid) | North 216.10, East 252.10, South 288.13: the half-inch grid |
| LibreOffice 25.8.7.3 (PDF export) | Each tab advances to the next 12-twip multiple, under 0.6pt | North 213.9, East 249.4, South 284.8: a 1.25cm grid, LibreOffice's own default interval | North 216.1, East 252.1, South 288.1 |
| Docxodus (before) | `InvalidOperationException: Sequence contains no matching element` | Same exception | Half-inch grid |
| Docxodus (after) | Each tab advances to the next 12-twip multiple (0.003in–0.007in) | Each tab advances nothing | Unchanged |

Word therefore reads 0 literally: there are no automatic stops, so a tab past the last custom stop
has no width. It does not fall back to the half-inch default, as it would if the element were
omitted, and it does not impose a minimum interval at 12 twips. LibreOffice differs at 0.

Why it threw: the tab pass generated only 100 automatic stops up front, which is 1,200 twips at a
12-twip interval and nothing at all at 0 (every stop sat at position 0). Once the pen passed the last
generated stop, the pass gave that tab a half-inch width and stopped measuring the paragraph, so the
later tabs had no width, rendered no tab element, and the flexible-tab renderer failed looking for one.

The fix: past the stops generated up front, the next automatic stop is computed on demand as the first
interval multiple beyond the pen, so every tab is measured and the pass never stops early. A zero
interval generates no automatic stops, as in Word: a tab with no stop ahead of it advances nothing.
Custom stops (and the left-indent stop) still apply, and a tab past them also advances nothing.
That part is inferred, not measured: the Word captures above have no custom stops or indent. A
negative value is schema-invalid; it is read as 0, Word's minimum, rather than as an absent element.
The next automatic stop after a position is the floor of position / interval, plus one, times the
interval, so a pen left of the margin (a negative indent) does not skip the multiple just after it.
This rounding is also inferred: it matches LibreOffice and the spec's definition of automatic stops
as interval multiples, but was not measured in Word.

What remains: the tab pass chooses each stop from its own estimate of the preceding text's width. In
the browser export, where no font metrics are available to that pass, the estimate ran about 10pt
wide on the lead text. At 12 twips each word therefore sits several points right of where LibreOffice
puts it (`TabNorth` at 237.6pt against 226.9pt in the fidelity bench's `tabs-default-interval-12`).
A zero-width tab shows the same offset, since the text before it is laid out at its estimated width:
in the issue's `tabs-0.docx` the browser export puts North at 185.0pt, where Word puts it at 180.3pt.
A half-inch grid absorbs the error, so the 720 control matches LibreOffice to 0.1pt.

- Code: `Docxodus/WmlToHtmlConverter.cs`: `CalculateSpanWidthForTabs` (interval), `CalculateSpanWidthTransform` (stop lookup).
- Tests: `Docxodus.Tests/DefaultTabStopIntervalTests.cs`.

## `w:ind` has two spellings for each edge: `w:start`/`w:left` and `w:end`/`w:right`

ECMA-376 Part 1, §17.3.1.12 names a paragraph's indent edges `w:start` and `w:end`; the transitional
schema keeps the older `w:left` and `w:right` for the same edges (both are "leading" and "trailing",
so a right-to-left paragraph swaps them the same way). Word writes `w:left`/`w:right`. LibreOffice
writes `w:start`/`w:end`, so any document that has been through a LibreOffice save uses that form.

```xml
<w:p><w:pPr><w:ind w:start="1440"/></w:pPr><w:r><w:t>Indented one inch.</w:t></w:r></w:p>

<!-- numbering.xml, a list level -->
<w:pPr><w:ind w:start="720" w:hanging="360"/></w:pPr>
```

Indent measured from the left margin (LibreOffice: text x position in its exported PDF; Docxodus:
the converted paragraph's CSS). The list level is `w:left`/`w:start="720" w:hanging="360"`.

| Renderer | paragraph, `w:left="1440"` | paragraph, `w:start="1440"` | list item, `w:left` level | list item, `w:start` level |
|---|---|---|---|---|
| LibreOffice 25.8.7.3 | 1.00 in | 1.00 in | marker 0.25 in, text 0.50 in | marker 0.25 in, text 0.50 in |
| Docxodus before #894 | `margin-left: 1.00in` | `margin-left: 0` | `margin-left: 0.50in; text-indent: -0.25in` | `margin-left: 0; text-indent: -0.25in` |
| Docxodus after #894 | `margin-left: 1.00in` | `margin-left: 1.00in` | `margin-left: 0.50in; text-indent: -0.25in` | `margin-left: 0.50in; text-indent: -0.25in` |

Word was not measured; it writes `w:left`/`w:right` itself.

Before #894 a list level written with `w:start` lost its indent but kept its hanging indent, so
`text-indent: -0.25in` pulled the marker left of the paragraph's box.

**Both spellings on one element.** Nothing seen in the wild writes both, but style inheritance
used to manufacture it: `FormattingAssembler.IndMerge` merged attribute by attribute, so a style's
`w:start` survived beside the paragraph's overriding `w:left`. The merge now treats each pair
(`start`/`left`, `end`/`right`, `startChars`/`leftChars`, `endChars`/`rightChars`) as one slot, the
way it already treats `firstLine` against `hanging`. On a source element that does carry both,
every reader prefers `w:start`/`w:end`, the strict-schema name.

#### Relevant code

- `WordprocessingMLUtil.IndLeadingAttribute` / `IndTrailingAttribute` (`Docxodus/PtOpenXmlUtil.cs`):
  the one rule. The converter (`CreateStyleFromInd`, the tab layout, bordered paragraph groups),
  `FormattingAssembler.AddTabAtLeftIndent`, `DocxSession.GetFormatting` and `IndentDelta`,
  `GetListMembership` and `IrReader.MapParaFormat` all read through it.
- `FormattingAssembler.IndMerge`: the one-slot merge.

#### Tests

- `Docxodus.Tests/WmlIndStartEndTests.cs`.

---

## Footnote numbers are the note's own reference run, and Word raises superscripts less than the browser (issue #1003)

**Reproducer** (`TestFiles/CA/CA008-Footnote-Reference.docx`, `word/footnotes.xml`):

```xml
<w:footnote w:id="1">
  <w:p>
    <w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>            <!-- 10 pt -->
    <w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>  <!-- vertAlign superscript -->
      <w:footnoteRef/></w:r>
    <w:r><w:t xml:space="preserve"> This is a test.</w:t></w:r>
  </w:p>
</w:footnote>
```

| Renderer | Number baseline above the note text's baseline |
|---|---|
| Word | 3 pt (0.30 em) |
| LibreOffice | not measured |
| Docxodus before #1003 (generic number in the page font, CSS `super` at 0.85 em) | 4.66 pt |
| Docxodus after #1003 (the note's own run, `<sup>` at the note's size) | 4.59 pt |
| Docxodus after #1016 (Word's superscript size and raise, below) | 3.45 pt |

**Analysis.** Word draws the number by rendering the `w:footnoteRef` run with that run's own formatting, so the number takes the FootnoteReference style's superscript at the note text's size. The paginated converter now does the same: `RenderPaginatedFootnoteNumber` converts a copy of that run with the display number in place of the marker. The rest of the gap came from how every superscript was raised, resolved by #1016 (next section).

**Code.** `WmlToHtmlConverter.RenderPaginatedFootnoteNumber` and the `.footnote-number[data-note-run]` rule.

## Superscript and subscript size and raise (issue #1016)

**Reproducer.** A run with `<w:vertAlign w:val="superscript"/>` (or `subscript`) next to an ordinary run of the same `w:sz`, in several faces and sizes.

Word reference PDFs of 8 faces at 8 to 288 pt give the following. Baselines in those PDFs fall on a 0.5 pt grid, so the large sizes are the precise ones:

| Face | Superscript raise (em) | Size | Subscript drop (em) | OS/2 `ySuperscriptYOffset` (em) |
|---|---|---|---|---|
| Calibri | 0.335 | 0.65 | ~0.095 | 0.477 |
| Aptos | 0.350 | 0.60 | ~0.075 | 0.350 |
| Times New Roman | 0.354 | 0.65 | ~0.076 | 0.453 |
| Arial | ~0.35 | 0.65 | ~0.073 | 0.477 |
| Verdana | 0.354 | 0.65 | ~0.073 | 0.453 |
| Georgia | 0.264 | 0.65 | ~0.076 | 0.265 |
| Courier New | 0.292 | 0.65 | ~0.105 | 0.422 |
| Cambria, up to 36 pt | 0.250 | 0.65 | ~0.08 | 0.246 |
| Cambria, 72 pt and up | 0.380 | 0.60 | ~0.088 | 0.246 |

| Renderer | Superscript | Subscript |
|---|---|---|
| Word | per face, above | per face, above |
| Chromium `vertical-align: super` / `sub` with `font-size: smaller` (Docxodus before) | 0.35 em (36 pt) to 0.41 em (8 pt), at 0.83 | 0.22 em (36 pt) to 0.27 em (8 pt), at 0.83 |
| Docxodus after | 0.345 em at 0.65 | 0.085 em at 0.65 |

**Analysis.** No single rule reproduces Word. Not a fixed fraction: the raise ranges from 0.25 to 0.38 em. Not the face's OS/2 superscript offset: Georgia and Aptos follow it, but Calibri, Arial, Times New Roman, Verdana and Courier New are raised well below it. And not one size-dependent rule: Cambria changes both its raise and its size between 36 and 72 pt. Word's size follows each face's OS/2 `ySuperscriptYSize` (0.65, Aptos 0.60) apart from Cambria's large sizes. HTML cannot express a per-face rule without per-face metrics, so the converter uses fixed values. These have the smallest worst-case error across the faces most documents use (Calibri, Aptos, Times New Roman, Arial): within 0.01 em of Word's superscript raise for all four. Georgia, Courier New and Cambria stay off by up to 0.1 em.

**Code.** `WmlToHtmlConverter.ScriptElement` and its constants, used by `ConvertRun` for `w:vertAlign`, by the footnote and endnote reference markers, and by the generic `.footnote-number` rule. `vertical-align` lengths are in the shrunken element's own em, so the raise is written as 0.345 / 0.65 em. `HtmlToWmlConverter` takes a `sup`/`sub` element's size from the text around it, so the smaller size does not round-trip into `w:sz`.

**Tests.** `WmlToHtmlScriptPositionTests`.

## Theme Colors

### `w:color`/`w:fill` are a CACHE; `w:themeColor`/`w:themeFill` are the authority

#### Symptom

None, in any file Word wrote — which is exactly what makes it worth documenting. Word rewrites the
cached literal whenever it applies a theme, so the two always agree and a renderer that reads the
wrong one is indistinguishable from a correct one. The divergence only surfaces in a document whose
theme was replaced without the caches being rewritten (a template swap, a programmatic edit, or a
producer other than Word).

#### Minimal XML reproducer

A table style declaring the same accent colour twice — once as a fill, once as a border — with a
deliberately stale cache on both:

```xml
<w:tblBorders>
  <w:top w:val="single" w:sz="4" w:color="0000FF" w:themeColor="accent5" w:themeTint="99"/>
  <!-- … -->
</w:tblBorders>
<w:tblStylePr w:type="firstRow">
  <w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="FF0000" w:themeFill="accent5"/></w:tcPr>
</w:tblStylePr>
```

with `accent5` = `4472C4` in `theme1.xml`. A conforming consumer paints the header `#4472C4` and the
border `#8EAADB` (accent5 at tint `0x99`), ignoring both stale literals.

#### The corner case

ECMA-376 treats the theme reference as authoritative and the `w:color`/`w:fill` attribute as the
last computed value, retained so a consumer that cannot resolve themes still has something to draw.
Word's tint formula is `value × tint + 255 × (1 − tint)`, floored — `4472C4` at tint `0x99` (153/255)
gives `8EAADB`, and at tint `0x33` (51/255) gives `D9E2F3`, which is exactly what a real file's cache
contains.

Docxodus resolved this correctly for run colour and for shading, but **border colour read the
literal**, so one table style could derive the same accent colour from two different sources.
Fixed; the two paths now agree.

#### Renderer comparison

Measured on `HC029-Table-Merged-Cells.docx`, whose colours come entirely from the
`Grid Table 4 Accent 5` style:

| Renderer | Header fill | Band fill | Border |
|---|---|---|---|
| Word | accent5 | accent5 tint 33 | accent5 tint 99 |
| LibreOffice | `#4472C4` | `#D9E2F3` | `#8EAADB` |
| Docxodus | `#4472C4` | `#D9E2F3` | `#8EAADB` |

All three agree, because that file's cache is in sync — which is why the tracked benchmark case
could not decide the question and a generated one had to.

#### A second requirement the reduced case exposed

Word stamps every `w:tr`/`w:tc` with a `w:cnfStyle` listing the conditional formats that apply to
it. Docxodus applies table-style conditional formatting (`w:tblStylePr` for `firstRow`, `band1Horz`,
…) from those hints rather than deriving band membership from `w:tblLook` and the row index, so a
hand-authored table without them renders with **no** header or band shading at all. Real files
always carry them; a generated regression must emit them too.

#### Relevant code

- `Docxodus/WmlToHtmlConverter.cs` — `ResolveThemeColor` / `ApplyTintShade`, used by
  `CreateStyleFromShd`, run colour, and (now) `GenerateBorderStyle`.

#### Tests

- `npm/tests/table-style-color.spec.ts` — a generated table whose cached literals disagree with the
  theme, asserting the theme wins for header fill, band fill, and border colour independently.

---

## Exact line spacing fixes the baseline independently of font size (#882)

An exact line can be shorter than the font it contains. Word keeps the declared line pitch and
places the baseline at approximately **80% of that height**, rather than centering the font box
or subtracting the font's descent. Glyphs can overlap adjacent lines and extend into the margins;
the measured Word PDFs clip them at the paper edge, not at every line or at the body margin.

The reproducer is a Letter page with 1in margins and three paragraphs of this form:

```xml
<w:p>
  <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>
  <w:r><w:rPr><w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif"/>
    <w:sz w:val="32"/></w:rPr><w:t>Line 1 of the body, typography and spacing.</w:t></w:r>
</w:p>
```

First baseline below the top margin, in points:

| Exact line | Font size | Word | LibreOffice 25.8 | Docxodus before | Docxodus after |
|---:|---:|---:|---:|---:|---:|
| 12 | 10 | 9.53 | 9.60 | 9.00 | 9.60 |
| 12 | 16 | 9.53 | 9.60 | 11.25 | 9.60 |
| 12 | 24 | 9.53 | 9.60 | 14.25 | 9.60 |
| 18 | 16 | 14.53 | 14.40 | 14.25 | 14.40 |
| 24 | 16 | 19.28 | 19.20 | 17.25 | 19.20 |

Word's numbers come from the PDF text origins captured on 2026-10-10. Its PDFs identify the creator
as Microsoft Word and embed TimesNewRomanPSMT for the requested Liberation Serif. The browser
regression uses a renamed Liberation Serif subset with the same vertical metrics. LibreOffice's
numbers are the earlier measurements recorded in #882. The small deviations from `0.8 × line`
reflect Word's quantized text origins.

The full-page fixture has 54 paragraphs at 16pt on exact 12pt lines. Word keeps all 54 on one page,
with first and last baselines at 81.53pt and 717.725pt from the paper top. The initial issue assumed
Word kept descenders inside the line and clipped glyph tops; the captured output disproves that
assumption. Docxodus previously centered the glyph boxes and treated their overhang as misplaced
content, so the export's corrective pass moved line 54 onto a second page.

`WmlToHtmlConverter` now retains the exact-spacing distinction in the paragraph CSS and marks its
runs. `alignExactLineBaselines` in `npm/src/line-metrics.ts` measures Chromium's baseline for each
font shape and applies a relative offset after pagination has split paragraphs. Keeping those
offsets out of measurement also preserves the range fragmenter's exclusion of positioned content.
Line boxes retain their exact heights, including mixed font sizes and hyperlink runs.

`preserveExactLineInk` expands the body's paint clip only for inline text in a paragraph whose
line boxes fit the body. The permitted ink must remain inside the paper and outside header,
footer, and footnote stories. Misplaced blocks and other overflow still use the corrective pass.
The clip is an explicit pixel inset: Chromium ignores `overflow-clip-margin` when only one axis
clips. PageMap measurement and offline re-verification honor that same inset.

Fixtures and the numbers-only Word record: `npm/tests/fixtures/exact-line-spacing/`.
Tests: `npm/tests/exact-line-spacing.spec.ts`. The #848 corrective-pass test in
`standalone-export.spec.ts` now uses minimum-spaced text, keeping its overflow coverage independent
of the authored exact-spacing exception.

## Tracked Drawings

### LibreOffice fails on tracked anchored header groups with text boxes

**Status:** Renderer limitation persists; shipped deliverable verification reports the specific risk (#1045).
**Measured:** 2026-10-10, Linux, LibreOffice 24.2.7.2 and 25.8.7.3.

The smallest failing combination in this investigation is a `w:ins` or `w:del` around a run
containing an anchored DrawingML group in a header, where the group contains text boxes. The
revision wrapper has this shape (drawing internals abbreviated):

```xml
<w:hdr>
  <w:p>
    <w:ins w:id="7" w:author="Reviewer" w:date="2024-01-01T00:00:00Z">
      <w:r><w:drawing>
        <wp:anchor ...>
          <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">
            <wpg:wgp>...<wps:wsp>...<wps:txbx><w:txbxContent>...</w:txbxContent></wps:txbx>...</wps:wsp>...</wpg:wgp>
          </a:graphicData></a:graphic>
        </wp:anchor>
      </w:drawing></w:r>
    </w:ins>
  </w:p>
</w:hdr>
```

`tools/diffharness/lo/tracked_drawings_fixture.py` supplies the complete literal XML, namespace
declarations and relationships. It creates two rectangles with invented text, without images or
external content. Replacing `w:ins` with `w:del` reproduces the same import failure. Both directly
authored revisions and public `DocxCompare.Compare` output fail, so the comparison engine alone
does not explain the problem.

The isolation matrix varies four dimensions independently and includes plain, insertion and
deletion versions of each combination: 2 × 2 × 2 × 2 × 3 = 48 packages.

| Control, relative to the failing tracked header group | LibreOffice 24.2.7.2 | LibreOffice 25.8.7.3 |
|---|---|---|
| Anchored group with text boxes in a header, inserted or deleted | Application error, no PDF | Application error, no PDF |
| Same group without revision wrapper | Renders | Renders |
| Single shape with text box | Renders | Renders |
| Group without text boxes | Renders | Renders |
| Inline group with text boxes | Renders | Renders |
| Anchored group with text boxes in the body | Renders | Renders |
| VML header text-box controls, plain and tracked | Renders | Renders |
| Accepted/rejected DrawingML comparison views | Renders | Renders |

Each version rendered 46 of the 48 matrix packages. With the original controls, four generated
insertion/deletion comparisons, their accept/reject views and paragraph-mark diagnostics, each
version rendered 67 of 73 packages. The same six packages failed with `Unspecified Application
Error` and no fresh PDF: the two matrix revisions, two directly authored header-group revisions,
and two DrawingML comparison outputs. Exit codes can differ between launches; failure handling
uses the actual process result and artifact presence rather than requiring a particular code.

All 57 input packages and 16 generated views have zero Office 2019 Open XML SDK validator errors.
The runner ties every validation record to the fixture's SHA-256. Native drawing/picture counts
in accepted comparison views match the right input, and rejected views match the left input.
Word desktop was not measured in this investigation. Docxodus's comparison and revision processor
produce schema-valid packages with those content results; this finding concerns LibreOffice's
import/conversion path, rather than Docxodus's HTML renderer.

#### Alternative encoding and preservation policy

Tracking only the paragraph mark (`w:pPr/w:rPr/w:ins` or `w:del`), leaving the drawing run outside
the revision, allows conversion. It fails the content contract: both accepted and rejected views
retain the drawing. For an insertion, rejection must remove it; for a deletion, acceptance must
remove it. Those diagnostic fixtures and both views remain in the matrix.

Inline placement also converts, but changes positioning semantics. The VML control demonstrates
a supported import path; it does not establish a general lossless conversion of a DrawingML
group. No equivalent safe revision encoding was identified by these experiments. The core
comparison output therefore retains the native DrawingML and its revision wrappers.

For text edits within an unchanged group, comparison now places revisions inside each textbox (#1557). The one-word header reproduction opens in LibreOffice 25.8.7.3 with this output, and the verifier no longer reports a revision around the group. Whole-group additions and removals still require the native wrappers and retain the warning.

The supported fallback for reviewing those whole-group changes is a **markup PDF companion** from the public `@docxodus/export` renderer, preserving the revision-bearing DOCX as the editable source:

```javascript
const result = await renderDocxArtifacts(redlineBytes, {
  outputs: ["pdf"],
  reviewProfile: "markup",
  commentProfile: "hidden",
  fontDirectories: verifiedFontDirectories,
});
// Deliver result.pdf as the review preview alongside the original redlineBytes.
```

The reproduced insertion and deletion both export with their label text and revision colors through the production AOT renderer. This is a preview fallback, not a LibreOffice-compatible tracked DOCX or a Word layout claim. Inspect the render report and preview for the actual document; if export fails, retain the DOCX and report the preview as unavailable. Delivery bundles expose the same policy through `DeliveryReviewProfile.Markup` and `DocxodusExportHostRenderer` (see [delivery rendering](architecture/delivery_bundle.md)). Original/final PDFs, if requested separately, are resolved views rather than a tracked review.

The harness added in #1048 did not protect shipped consumers: it only recorded the conversion
failure, and v15 output still triggers it. Inspect the **actual output**, since a comparison of
two clean inputs can introduce the failing revision wrapper:

```csharp
var redline = DocxCompare.Compare(original, revised);
var report = DeliverableVerifier.VerifyDeliverable(redline); // Docxodus.Verification
var risks = report.Findings.Where(f => f.Code == "render.libreoffice_tracked_header_group");
```

The finding identifies the affected header part and XPath and recommends preserving the original
DOCX and its revisions while selecting another renderer verified for that document. It is a
static compatibility warning, not a claim that a conversion was attempted or that the DOCX is
invalid. Standard verification reports it; Strict verification blocks delivery on the warning.
The same finding travels through session verification, the shared verification JSON, and delivery
validation reports. Compatibility branches are reported conditionally on the renderer selecting
the implicated drawing. The detector never combines geometry or text boxes from different
drawings or branches. Direct invocation of LibreOffice can still fail; verification does not
rewrite the native package or replace the renderer.

`tools/diffharness/lo/lo_render.py` provides explicit conversion handling for Linux harness callers:

- It converts a byte copy using an isolated LibreOffice profile and temporary output directory.
- JSON reports the renderer version, process result, diagnostics, source SHA-256, revision/drawing
  metadata and source preservation. `status` is `rendered`, `failed` or `unavailable`.
- Nonzero exit, timeout, missing fresh PDF, invalid PDF signature and workspace/output failures
  are distinct failure codes. The CLI exits nonzero for every unsuccessful conversion.
- A timeout terminates the renderer's isolated process group. A successful PDF is published by
  replacing its destination entry, so an existing symlink or hard link cannot overwrite the DOCX.
- It preserves the input and performs no revision flattening or shape rewrite. A known drawing
  combination is diagnostic metadata, not a blanket rejection of unmeasured renderer versions.

`rendered` confirms a fresh PDF conversion and signature, not visual fidelity. Callers must honor
the JSON status and `pdf` field; a pre-existing destination PDF is not evidence of success.

#### Reproduce and verify

From the repository root, with .NET 10 and LibreOffice installed:

```sh
python3 tools/diffharness/lo/tracked_drawings_fixture.py "$PWD" /tmp/tracked-drawings-fixtures
python3 tools/diffharness/lo/tracked_drawings_matrix.py /tmp/tracked-drawings-fixtures /tmp/tracked-drawings-current
python3 tools/diffharness/lo/tracked_drawings_matrix.py /tmp/tracked-drawings-fixtures /tmp/tracked-drawings-older --soffice /path/to/older/soffice
python3 -m unittest discover -s tools/diffharness/lo -p 'test_*.py'
```

Use an empty fixture directory initially. Each matrix run writes `results.json` containing every
conversion observation, including the six failures. Exit 0 means the measured baseline matches
24.2.7.2 or 25.8.7.3; it does not mean every fixture rendered. Unexpected control failures or
changed measured behavior exit 1. An unmeasured version exits 2 unless a control failed, and its
observations remain available for investigation. The older version was the official 24.2.7.2
Linux archive, extracted locally without changing the system installation.

Relevant core paths are `DocxCompare.Compare`, `IrMarkupRenderer`'s header markup,
`RevisionProcessor.AcceptRevisions` / `RejectRevisions`, and
`WordprocessingClosureInspector.InspectStaticRenderRisks`. The detector leaves comparison and
resolution unchanged. Unit tests cover public verification of comparison output, native drawing
content and geometry after accept/reject, and controls. Harness tests cover failure reporting,
artifact freshness, process cleanup and source preservation, and run in CI without requiring a
LibreOffice installation.


## Fields: a `PAGE` result is formatted by the field, not by its cached result run (issue #1115)

**Status:** Documented, Docxodus matches the reference (October 2026)

A page-number field's cached result can carry run formatting that the field's instruction does not:

```xml
<w:fldSimple w:instr=" PAGE \* Arabic "><w:r><w:rPr><w:i/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>
<!-- complex form: the instruction run is unformatted, only the result run is italic -->
<w:r><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:instrText xml:space="preserve"> PAGE \* Arabic </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:rPr><w:i/></w:rPr><w:t>1</w:t></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

| Form | Word | LibreOffice 25.8.7.3 | Docxodus (paginated) |
|---|---|---|---|
| Simple `PAGE` with italic cached result | Not yet captured | Upright current page number | Upright current page number (from #1115) |
| Complex `PAGE`, unformatted instruction, italic result | Not yet captured | Upright current page number | Upright current page number |
| Legacy `w:pgNum` in an italic run | Not yet captured | Block dropped | Italic decimal number |

Word documents a field result updated without `\* MERGEFORMAT` as taking its formatting from the field
code rather than from the previous result; LibreOffice behaves that way for both field forms. Before
#1115, a simple field was flattened to its cached text and kept the stale value on every page. The
converter now marks it like a complex field (`data-field`/`data-field-format`). The paginator replaces
the whole marked result (`substitutePageNumberFields`), so the cached run's formatting is
intentionally not reproduced. A `\* MERGEFORMAT` result that should keep prior formatting, and Word's
own output, still need a Word capture before Docxodus models them. Evidence: docx-fidelity-bench
`paragraphs-page-number-*` cases (bench issue #26).

## Fields: a deleted `PAGE` field keeps its code in `w:delInstrText` (issue #1272)

**Status:** fixed; Docxodus matches LibreOffice; Word not yet captured (October 2026)

A field deleted under tracked changes moves its instruction from `w:instrText` to `w:delInstrText`,
just as its text moves from `w:t` to `w:delText`:

```xml
<w:del w:id="31" w:author="Review Example" w:date="2026-09-12T10:00:00Z">
  <w:r><w:delText xml:space="preserve">Folio </w:delText></w:r>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:delInstrText xml:space="preserve"> PAGE </w:delInstrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:delText>1</w:delText></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
</w:del>
```

| Two-page footer, markup view | Word | LibreOffice | Docxodus before #1272 | Docxodus now |
|---|---|---|---|---|
| Deleted `Folio {PAGE} / {NUMPAGES}` | Not yet captured | `Folio 1 / 2`, `Folio 2 / 2` | `Folio 1 / 2` on both pages | `Folio 1 / 2`, `Folio 2 / 2`, struck through |
| Same footer, not deleted (control) | Not yet captured | `Folio 1 / 2`, `Folio 2 / 2` | `Folio 1 / 2`, `Folio 2 / 2` | unchanged |

`FieldRetriever.InstrText` read only `w:instrText`, and `WmlToHtmlConverter`'s revision wrappers
(`w:del`, `w:ins`, `w:moveFrom`, `w:moveTo`) converted their children run by run, so a field wholly
inside one was never grouped and never got its `data-field` marker. The field reader now reads
`w:delInstrText` for a deleted field, one whose begin character is inside a `w:del` or `w:moveFrom`
(a move source may also keep its code as `w:instrText`, as Word writes it). A live field still means
only its live `w:instrText`: one whose code was edited under tracking carries the old code as
`w:delInstrText` beside the new code as `w:instrText`, and a live field whose whole code was deleted
has no code at all. A wrapper that wholly contains a field groups it like paragraph content; a wrapper
inside an open field, or one a field crosses, does not, because the enclosing content already grouped
that field. Word often writes a deleted field as one `w:del` per run, each with its own id and
sometimes its own date. When every part of the field that shows text is the same kind of revision
(deletion or insertion), the marker is placed inside the revision that holds the result, because the
paginator replaces the marker's text and would otherwise drop the deletion styling. With deleted
content hidden, a deleted field shows nothing and gets no marker. The accepted view never sees the deleted
field: revisions are accepted before conversion. Evidence: docx-fidelity-bench `paragraphs-page-number-deleted-field` and its `-control`.

## Footnotes: how much of a page a long note may take (issue #1119)

**Status:** Docxodus matches LibreOffice; Word not yet captured (October 2026)

A note longer than a page continues on following pages. How much of each page it may use decides
where every later note line lands. Measured with LibreOffice 25.8.7.3 on one citing paragraph whose
footnote is a long run of exact-spaced lines (docx-fidelity-bench `notes-explicit-breaks-*`):

| Body height | Line height | Lines on a note-only page | Lines on the citing page |
|---|---|---|---|
| 468 pt | 4 pt | 107 | 107 |
| 648 pt | 4 pt | 150 | 150 |
| 864 pt | 4 pt | 202 | 202 |
| 1008 pt | 4 pt | 236 | 236 |
| 648 pt | 18 pt | 33 | 33 |
| 864 pt | 18 pt | 44 | 44 |

Every row fits one rule: the note container, including about 12.8 pt of separator and spacing,
may take at most 95% of the body area. The body keeps a twentieth even on a page with no body text.

| | Word | LibreOffice 25.8.7.3 | Docxodus before | Docxodus after |
|---|---|---|---|---|
| Citing page of the last body block | Not yet captured | ≤ 95% of body, less the body used | ≤ 60% | ≤ 95%, less the body used |
| Note-only continuation page | Not yet captured | ≤ 95% of body | ≤ 60% (five pages for a 90-line note) | ≤ 95% (three pages) |
| Body text still to place | Not yet captured | ≤ 95%: about 94% on page 5 of `TestFiles/NVCA-Model-COI.docx`, whose body continues on page 6 (measured for issue #1151) | ≤ 60% | ≤ 60% (unchanged) |

Docxodus applies the 95% limit through `noteBandLimit` and `MAX_EXHAUSTED_BODY_FOOTNOTE_AREA_RATIO`
in `npm/src/pagination.ts`, only once every body block is placed. The 60% cap that protects body
text still waiting for the page is unchanged, although LibreOffice lets notes take up to 95% there
too. Raising it to 95% leaves the NVCA charter's page count unchanged once its notes begin beside
their citations (issue #1151), and it changes the established layout of several paginator cases,
so it is left for its own change. Word's own limit needs a Word capture before either renderer's
value is treated as Word behaviour.

## Footnotes: a note begins on the page that cites it (issue #1151)

**Status:** Docxodus is within one page of LibreOffice on the NVCA model charter; Word not yet captured (October 2026)

A footnote whose citation sits near the bottom of a page may not fit in what is left of it. A renderer
can move the citing line to the next page, so that the note begins beside it, or keep the line and
start the note on the next page instead. Reproducer: `TestFiles/NVCA-Model-COI.docx`, 94 notes,
many of them longer than a third of a page, on 11pt Times New Roman body text.

| | LibreOffice 25.8.7.3 | Docxodus before #1151 | Docxodus after |
|---|---|---|---|
| Notes that begin on a later page than their citation | 1 of 94 | 23 | 0 |
| Pages holding notes and no body text | 0 | 2 (pages 6, 7) | 0 |
| Paginated view, total pages | 48 | 51 | 49 |
| Paginated editor (never splits a paragraph), total pages | — | 53 | 54 |

Measured with #1130's 6pt spacing between notes in place. Without it these changes gave 48 pages,
LibreOffice's count. LibreOffice lays out the same 6pt gaps, so they do not account for the
remaining page by themselves. The pages first part around pages 18–21: Docxodus carries a few lines
of a note onto the next page where LibreOffice has finished it, and from there trails it by up to a
page. That drift is not yet located.

LibreOffice's one exception is note 4. The first line of the "Fourth" paragraph cites it at the foot
of page 4, the notes already there fill the page, and LibreOffice keeps the line on page 4 and begins
the note on page 5. Docxodus moves that line to page 5, as it does for every other citation. Keeping
a note with its citation is the aim here; it has not been checked against a Word reference.

**What Docxodus did.** The paginator placed a paragraph whose lines fit and then, when one of its
notes could not start in the space left, deferred the whole note to the next page while the citation
stayed behind. The next page received the deferred notes before its own, ran out of room in turn,
and deferred more, until a page held nothing but notes. Two limits made this common:

- A paragraph that cites a note could not be split across pages at all, nor could a paragraph
  written as `h1`–`h6` (any Word paragraph whose style has an outline level, which in this charter
  is most numbered clauses), nor one that opens with a list number. Such a paragraph moved whole or
  not at all.
- A note paragraph that opens with a tab after its number (the FootnoteText style's
  `<w:tab w:val="left" w:pos="360"/>`, which 94 of the charter's notes use) could not be split
  either, so such a note either fitted whole or did not start.

**Fix.** `npm/src/pagination.ts`:

- `notesCanStartOnPage` answers whether a set of new notes can begin in the note band left beside
  a given amount of body: each fits whole except the last, which may split if its first line fits.
  When a block's notes cannot all start, the paginator splits the paragraph above the line whose
  citation fails (`tryFragmentParagraph`: a note-aware split breaks only where a visual line
  starts, so the citing line moves whole, with every citation on it), or, when the paragraph
  cannot be split because it keeps its lines together, moves it whole to the next page. The note
  is still deferred, as before, for a block that already starts its page, for a table (moving it
  whole would leave much of the page empty; splitting it at the citing row is not attempted), for
  a paragraph that a keep-with-next block before it keeps with (moving it would strand that block
  at the foot of the page), and in the paginated editor, which splits no paragraph: moving each
  citing paragraph whole there would leave more of every page empty than Word's split does. The
  editor's count rises by one page, from 53 to 54.
- `canFragmentParagraph` admits paragraphs written as `h1`–`h6` and paragraphs that cite notes; a
  head's notes are placed with the head.
- `leadingAtomicBoxes` lets a paragraph that opens with a list number, a note number or an empty
  tab box be split; no split point falls inside those boxes, so they stay whole with the first
  fragment.
- A paragraph is split for being too tall only when its own lines do not fit. When it is its notes
  that do not fit, the notes are split instead (earlier, every split left a paragraph that still
  could not take its notes whole, and it shrank word by word).
- Moving a citing line is worthwhile when a fresh page offers the note more room than is free on
  this one, which is the case when an earlier note's continuation already fills this page's note
  area. The test compares that free space, not the size of the area.
- The note cap judges only the notes a block adds. A block that cites nothing was refused once a
  carried continuation filled the capped area, so the page kept its notes and lost its body text
  (this also happened before #1151).

Tests: `npm/tests/pagination-note-citation-placement.spec.ts`.

## Paragraph spacing: consecutive numbered paragraphs keep their spacing after (issue #1151)

**Status:** Docxodus matches LibreOffice (October 2026)

```xml
<w:style w:type="paragraph" w:styleId="Heading2">
  <w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="4"/></w:numPr><w:spacing w:after="240"/></w:pPr>
</w:style>
<!-- three consecutive paragraphs in this style: FIRST, SECOND, THIRD -->
```

| Gap between FIRST and SECOND, NVCA model charter page 4 | |
|---|---|
| LibreOffice 25.8.7.3 | 24.7pt (one 12.65pt line and 12pt of spacing after) |
| Docxodus before #1151 | 12.5pt (no spacing) |
| Docxodus after | 24.64pt |

The markup's only property for removing the spacing between two paragraphs is
`w:contextualSpacing`, which applies between paragraphs of the same style (Word's List Paragraph
style sets it, which is why ordinary bulleted lists are tight). Nothing in these paragraphs sets
it, and LibreOffice keeps the spacing; Word has not been checked against a reference for this
document. The converter, following the original OpenXmlPowerTools behaviour, also
dropped the spacing after of every paragraph but the last in a run of paragraphs from one numbered
list. A numbered legal document lost its spacing between clauses: in the NVCA charter, 1. → 2.,
FIRST → SECOND → THIRD, "General" → "Voting", and the space after the "A. COMMON STOCK" heading.

**Fix.** `ApplyContextualSpacing` (formerly `GroupAndVerticallySpaceNumberedParagraphs`) in
`Docxodus/WmlToHtmlConverter.cs` groups adjacent paragraphs by style and checks each paragraph's own `w:contextualSpacing`. Numbering
no longer suppresses spacing. Restoring the spacing added two pages to the charter's paginated view
(measured before #1130),
height LibreOffice also lays out.

**Automatic spacing.** The ordinary-body subset is now handled separately, as described below.
List membership still never removes an explicit spacing value whose automatic flag is off.

Tests: `Docxodus.Tests/NumberedParagraphSpacingTests.cs`.

### Automatic spacing at ordinary body boundaries (#1553)

```xml
<w:p><w:pPr><w:spacing w:before="100" w:after="100"
  w:beforeAutospacing="1" w:afterAutospacing="1"/></w:pPr>
  <w:r><w:t>First</w:t></w:r></w:p>
<w:p><w:pPr><w:spacing w:before="100" w:after="100"
  w:beforeAutospacing="1" w:afterAutospacing="1"/></w:pPr>
  <w:r><w:t>Second</w:t></w:r></w:p>
```

The [issue author's Word print](https://github.com/JSv4/Docxodus/issues/1553#issuecomment-6701328156)
confirmed 14 pt automatic gaps, overriding explicit values, including entering and leaving a list.
Two items in the same list instead had zero gap. Those files lacked default paragraph spacing;
their approximately 16 pt natural line height is separate from the gap. The isolated regressions
declare an exact 16 pt line so they do not depend on Word's default line-height choice.

`Internal/AutomaticParagraphSpacing.cs` records each paragraph's original eligible body boundary
and concrete list identity before markup rewrites. The resulting own-side gap survives cloning
in the existing rendering namespace. After formatting assembly resolves inherited automatic flags,
the gap replaces only enabled sides; contextual suppression and the neighbor's explicit space still
apply. The stateless block API reuses the session renderer, including its real neighboring context.
It no longer builds a single-paragraph shell that loses contextual spacing.

**Edges, measured in Word 2024 (November 2026).** Fixtures: Times New Roman 12pt, exact 16pt lines,
`w:before="100" w:after="100"` under both flags; controls set the flags off with 280 or 100 twips.
Gaps are PDF baseline steps less 16pt.

| Boundary | Word gap | Docxodus before → after |
|---|---:|---:|
| First paragraph of the document, space before | 0 | 5pt → 0 |
| First / last paragraph of a table cell, before / after | 0 / 0 | 5pt → 0 |
| Between paragraphs of one cell | 14pt | 5pt → 14pt |
| Paragraph next to a table, either side | 14pt | 5pt → 14pt |
| Across a bookmark, a block content control or a continuous section break | 14pt | 5pt → 14pt |
| Bordered paragraph (equals the explicit-280 control) | 14pt | 5pt → 14pt |
| Paragraph holding a tracked run insertion | 14pt | 5pt → 14pt |
| First paragraph of a header, then between header paragraphs | 0, then 14pt | 5pt → 0, then 10pt → 14pt |
| Last paragraph of a header: space after, which pushes the body down | 14pt | 5pt → 14pt |
| Between footer paragraphs; last paragraph of a footer, space after | 14pt; 14pt | 10pt → 14pt; 5pt → 14pt |
| First / last paragraph of a table cell in a header, then between them | 0 / 0, then 14pt | 5pt → 0 / 0, then 5pt → 14pt |
| Control: explicit 14pt + 14pt (5pt + 5pt) between header or footer paragraphs, flags off | 14pt (5pt) | 28pt (10pt) → 14pt (5pt) |
| `doNotUseHTMLParagraphAutoSpacing`: flags ignored, explicit 5pt kept | 5pt edges, **10pt** between | 5pt edges, 5pt → 10pt between (next section) |

`AutomaticParagraphSpacing` now finds each paragraph's neighbors in its story's block sequence: the
body, a header, a footer, or a table cell in one of them (content controls and custom XML are
transparent; bookmarks and other markup are skipped). No neighbor gives 0, except after the last
paragraph of a header or footer, where Word keeps the 14pt: the body below an automatic header, and
an automatic footer's lines, sit exactly where the explicit-280 controls put them. A table gives 14pt. Frames, floating tables and deleted paragraph
marks or rows keep their explicit values, as do notes and text boxes. The converter stamps and
applies the header and footer parts with the main document.

**Inserted paragraph marks and rows.** Word gives a paragraph whose mark is a tracked insertion (`w:ins` or
`w:moveTo` in `w:pPr/w:rPr`) the same 14pt, and one next to a table whose rows are tracked insertions: the
paragraph is there whether the insertion is shown or accepted. Both kept the explicit values here,
which put each new paragraph of a redline 9pt too close to the next. A deleted mark still keeps them: accepting it
joins the paragraph to the next one, and what Word shows for it has not been measured.

The control row was a renderer bug of its own: the paginated header and footer bands are flex
columns (the footer's is bottom-anchored), and flex items never collapse their margins, so every
pair of running-story paragraphs printed both spaces; #1432 had matched the band's measurement to
that. `measureHeaderFooterHeight` in `npm/src/pagination.ts` now puts the story's paragraphs in one
block, which every page copy clones, so they collapse as in the body while the band's single flex
item still holds the first paragraph's space before and the last one's space after, as Word does.
Docxodus now prints the header fixtures within 1pt of Word, and the body below an automatic header
lands at 124.5pt against Word's 124.8pt (117pt on `main`, which kept the explicit 5pt values and added them).

Tests: `HtmlAutomaticSpacingTests` (`StoryParagraphsUseTheirStoryNeighborsAndEdges` for the stories),
`DenseTextParagraphTests`, `npm/tests/export-automatic-spacing.spec.ts`, and for the bands
`npm/tests/page-map-story-spacing.spec.ts` and `npm/tests/export-story-spacing.spec.ts`.

### `w:doNotUseHTMLParagraphAutoSpacing` adds the two spaces (#1553)

```xml
<w:settings><w:compat><w:doNotUseHTMLParagraphAutoSpacing/></w:compat></w:settings>
<!-- document.xml -->
<w:p><w:pPr><w:spacing w:before="280" w:after="280"/></w:pPr><w:r><w:t>First</w:t></w:r></w:p>
<w:p><w:pPr><w:spacing w:before="280" w:after="280"/></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>
```

The setting (Word's "Don't use HTML paragraph auto spacing", written into files converted from
Word 97-2003) does not change the automatic value. Word ignores both automatic flags and keeps the
cascaded explicit values, and between two paragraphs it **adds** the first one's space after to the
second one's space before, where it otherwise takes the larger. Measured in Word 2024 (November 2026)
with the fixtures above: Times New Roman 12pt, exact 16pt lines, gap = PDF baseline step less 16pt.
Docxodus is its own PDF export.

| Boundary, under the setting | Word gap | Docxodus before → after |
|---|---:|---:|
| 14pt after, then 14pt before | 28pt | 14pt → 28pt |
| 5pt + 5pt with both flags on, also between items of one list | 10pt | 5pt → 10pt |
| Space after or before cascaded from `w:docDefaults` (10pt after, 3pt before) | 13pt | 10pt → 13pt |
| Across a bookmark, a block content control or a continuous section break (14 + 14) | 28pt | 14pt → 28pt |
| Section break onto a new page (14 + 14): space before at the top of the new page | 14pt | 14pt (unchanged) |
| `w:pageBreakBefore` paragraph at the top of the page | 0 | 0 (unchanged) |
| Next to a table, 5pt on each side | 5pt | 5pt (unchanged) |
| First paragraph of the document or a cell, last of a cell (5pt explicit) | 5pt | 5pt (unchanged) |
| Contextual 5pt after, then 14pt before (same style) | 14pt | 9pt → 14pt |
| Contextual 14pt after, then 5pt before | 5pt | 0 → 5pt |
| 5pt after, then contextual 14pt before | 5pt | 5pt (unchanged) |
| Flags on, no values and no `w:pPrDefault` | 0 before, 8pt after | 0 (#1652) |

So contextual spacing still removes the flagged paragraph's own space, but the space after it gives
up no longer absorbs the next paragraph's space before. The last row is Word's own default paragraph
spacing for a styles part without `w:pPrDefault` (#1652), not a property of this setting.

`Internal/AutomaticParagraphSpacing.cs` resolves the setting once. For each paragraph whose original
neighbor above, in the same body, header, footer or cell, is an eligible paragraph, it records that paragraph's
resolved space after before the markup is rewritten; after formatting assembly the value is added to
the paragraph's own space before. A table, a frame, a tracked paragraph mark, or a section break whose
next section is not continuous ends the sum. Every renderer, CSS and the paginator alike, collapses
adjacent margins to the larger one, and `max(after, after + before)` is the sum, so no renderer
changes. In a table cell the sum reads the space after of the paragraph rendered above, because a
table style can set it and the style cascade read before assembly does not include table styles.
The contextual rule then applies to the summed value, which gives the rows above.

A bordered paragraph's spacing lies outside its border box (#1677, below), so the sum collapses
with it like any other paragraph's.

Tests: `HtmlAutomaticSpacingTests` (`CompatibilitySpacingAddsTheSpaceAfterAbove`,
`CompatibilitySpacingInACellAddsTheRenderedSpaceAfter`) and `npm/tests/export-automatic-spacing.spec.ts`.

### Contextual spacing belongs to each paragraph (#1553)

The neighbor need not enable the setting. ECMA-376 17.3.1.9 removes the enabled
paragraph's own spacing on a side touching the same style. Word 2024 (November 2026) shows
the space after a flagged paragraph gives up still absorbs that much of the next paragraph's
space before: the gap is `max(0, before - after)`, so the neighbor's spacing participates only
beyond it. With both paragraphs in the same style:

```xml
<w:p><w:pPr><w:spacing w:after="240"/><w:contextualSpacing/></w:pPr>
  <w:r><w:t>First</w:t></w:r></w:p>
<w:p><w:pPr><w:spacing w:before="0"/></w:pPr>
  <w:r><w:t>Second</w:t></w:r></w:p>
```

| Probe | Word | LibreOffice 25.8.7.3 | Docxodus before / after |
|---|---|---|---|
| Issue `context-after-first.docx` | 13.75pt step, confirmed by the author | Not recaptured here | Previously retained the unwanted 12pt; now suppresses it |
| Authored Oak body, 16pt exact line, first-only after-space | Not printed | 16pt step | 12pt unwanted gap / zero authored gap |
| Oak body, second-only before-space | Not printed | 16pt step | 12pt unwanted gap / zero authored gap |
| Oak body, first-only flag and neighbor's 6pt before-space | Not printed | 22pt step | 12pt gap / 6pt (#1600) / 0 now, as Word's rule gives |
| Flagged 5pt after, then 14pt before (Word 2024) | 9pt gap | Not captured | 14pt / 9pt |
| Flagged 14pt after, then 5pt before (Word 2024) | 0 | Not captured | 5pt / 0 |
| 5pt after, then flagged 14pt before (Word 2024) | 5pt gap | Not captured | 5pt / 5pt |
| Flagged 14pt after, a bookmark, then the same style (Word 2024) | 0 | Not captured | 14pt / 0 |
| Oak text boxes, first-only flag | Not printed | Retains 12pt; VML also adds inset | 12pt unwanted gap / zero authored gap |

The Word measurement is from [the author's print results](https://github.com/JSv4/Docxodus/issues/1553#issuecomment-6701328156),
not a new local Word capture. The exact-line Oak fixtures isolate spacing from natural
line-height defaults. Their two native textbox references remain ineligible because
LibreOffice disagrees with the declared spacing/position; no Word textbox parity is claimed.

`ApplyContextualSpacing` now groups by resolved style, including implicit default styles,
then gates each side with that paragraph's resolved on/off value. A bookmark or other markup
holding no block does not separate the two paragraphs; a table does. Native regressions and
the public PDF tests cover body text and both textbox formats, including direct-off
overrides and neighbor-owned space. Automatic spacing is a separate remaining part of #1553.

### A paragraph border encloses the text, not the paragraph's spacing (#1677)

```xml
<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="320" w:lineRule="exact"/></w:pPr><w:r><w:t>Open</w:t></w:r></w:p>
<w:p><w:pPr>
  <w:pBdr>
    <w:top w:val="single" w:sz="4" w:space="1" w:color="000000"/>
    <w:left w:val="single" w:sz="4" w:space="1" w:color="000000"/>
    <w:bottom w:val="single" w:sz="4" w:space="1" w:color="000000"/>
    <w:right w:val="single" w:sz="4" w:space="1" w:color="000000"/>
  </w:pBdr>
  <w:spacing w:before="280" w:after="280" w:line="320" w:lineRule="exact"/>
</w:pPr><w:r><w:t>First</w:t></w:r></w:p>
<w:p><w:pPr><w:spacing w:before="280" w:after="280" w:line="320" w:lineRule="exact"/></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>
```

Word draws the border around the text and `w:space` only. The space before lies above the top
border and the space after below the bottom border, and there each behaves as an unbordered
paragraph's does: it collapses with the neighbour's spacing, is kept at the top of the first page
and at the edges of a table cell, and is dropped at the top of a later page. Paragraphs that share
one border keep the spacing between them inside the box. Shading without a border already covered
the text lines only.

Measured in Word 2024 (build 16.0.20326, November 2026): Times New Roman 12pt, exact 16pt lines,
14pt before and after, a 0.5pt border with `w:space="1"`. Positions are points from the page top,
read from Word's PDF; Docxodus is its own PDF export.

| Case | Word | Docxodus before | Docxodus after |
|---|---|---|---|
| Top border after "Open" (line ends at 88) | 102.0 (14pt below) | 88.0 | 102.0 |
| Bottom border | 120.5 | 134.5 | 120.5 |
| Baseline step, bordered "First" to "Second" | 31.56 (16 + 1.5 + 14) | 45.75 | 31.5 |
| The same under `w:doNotUseHTMLParagraphAutoSpacing` (#1553) | 45.56 (16 + 1.5 + 28) | 59.25 | 45.75 |
| Three paragraphs in one box: step between members | 30 (16 + 14) | 30 | 30 (unchanged) |
| Last member's bottom border to the next paragraph's line | 14 | 28 | 14 |
| Two different boxes one after the other: gap between the borders | 14 | 28 (borders touch, 14 inside each) | 14 |
| 20pt after above a box with 10pt before: gap to the top border | 20 | 20, then 10 inside the box | 20 |
| Box first in the document: top border below the page margin | 14 | 0 (14 inside the box) | 14 |
| Box first or last in a table cell: border to the cell edge | 14 | 0 (14 inside the box) | 14 |
| Box before or after a table: border to the table | 14 | 0 (14 inside the box) | 14 |
| Box moved to the top of page 2: top border below the margin | 0 | 0, text 14pt low | 0 |
| A box split by a page: border open at the break, no space before the continuation | yes | yes | yes (unchanged) |
| Top-only, bottom-only border (`w:top`, `w:bottom` alone) | as above, on that side | spacing inside | as Word |

`CreateBorderDivsCore` (`Docxodus/WmlToHtmlConverter.cs`) wraps a run of paragraphs with the same
border in one `div` that draws the border. It left the first paragraph's `margin-top` and the last
paragraph's `margin-bottom` on the paragraphs, inside the box, where CSS cannot collapse them with
the neighbours' margins. `MoveOuterSpacing` now moves those two margins onto the wrapper; the frame
slot's existing rule for a frame's trailing space is the same function. The paginator treats the
wrapper's top margin as paragraph space-before (`hasParagraphSpacing` in `npm/src/pagination.ts`),
so it drops it at the top of a later page.

Tests: `ParagraphBorderOuterSpacingTests` and `npm/tests/export-bordered-paragraph-spacing.spec.ts`.

### The box around bordered paragraphs: `w:between`, contextual spacing, page starts, shading (#1692)

Four more things Word 2024 (build 16.0.20326, November 2026) does with the box, measured with the
fixtures of #1677: Times New Roman 12pt on exact 16pt lines, a 0.5pt box with `w:space="1"`, 14pt
before and after unless noted, and an explicit `w:pPrDefault`. Positions are points from the page
top in each renderer's PDF; Docxodus is its own PDF export.

**`w:between`.** A paragraph's `w:between` is the rule Word draws *below* it when the next
paragraph is in the same box. Paragraphs whose borders differ only in `w:between` still share one
box, and each boundary is assembled from both neighbours:

```xml
<w:pBdr><w:top …/><w:left …/><w:bottom …/><w:right …/>
  <w:between w:val="single" w:sz="4" w:space="1" w:color="000000"/></w:pBdr>
```

| Boundary between two members | Word: from one line's end to the next line's top |
|---|---|
| both have `w:between`, 14pt after / 14pt before | 14 (spacing), 1 (`w:space`), 0.5 (rule), 1 (`w:space`): step 32.5 |
| both have it, no spacing | 1, 0.5, 1: step 18.5 |
| only the upper has it | 14, 0.5 (rule), 1: step 31.5 |
| only the lower has it | 14, 1, no rule: step 31 |
| 20pt after above, 5pt before below | 20, 1, rule, 1 |
| 5pt after above, 20pt before below | 5, 1, rule, 1, then the remaining 15 |
| a 3pt rule with `w:space="4"` | 14, 4, 3, 4 |

So the rule and the `w:space` below it belong to the upper paragraph, the `w:space` above it to the
lower one, and the spacing collapses to the larger value with the upper paragraph's space after
above the rule. The rule runs from side border to side border. When the box splits across pages
between two members, Word draws nothing at the foot of the first page and the rule at the top of
the next, with its `w:space` below it and no space before. A `w:pBdr` that has only `w:between`
draws the rules and no box.

`BorderGroupKey` no longer includes `w:between`, so such paragraphs share a box.
`CreateBorderDivsCore` gives each member after the first the upper paragraph's rule as its own
`border-top` with the rule's `w:space` as `padding-top`, and gives the upper paragraph the lower
one's `w:space` as `padding-bottom`. Being the lower paragraph's top border is what takes the rule
to the next page with it. The spacing around the rule is padding as well (see "Inside the box"
below), which puts the rule below the space after and above the rest of the space before, so
Docxodus matches every row above. A box that has only `w:between` draws its rules across the text
width; Word extends them 1.4pt past it on each side, as it does unbordered shading.

**`w:contextualSpacing`.** The rule of #1553 holds across the edge of a box exactly as between
unbordered paragraphs. With one style throughout and the flag on every paragraph, the top border
sits directly below the line above (88.0) and the next paragraph directly below the bottom border;
two different boxes touch. With the flag only on the boxed paragraph, the neighbour's 14pt after
stays above the box and the next paragraph's 14pt before is absorbed below it. Another style beside
the box removes nothing. `ApplyContextualSpacing` ran once per box and looked for neighbours inside
it; it now takes the whole run of sibling blocks and the range to render, so the neighbour is the
nearest block whichever box it is in.

**Page start and keeps.** The paginator reads `data-page-break-before` and `data-keep-with-next`
from the block it places, which for bordered paragraphs is the box, while the converter wrote them
on the paragraphs.

| Case | Word | Docxodus before | Docxodus after |
|---|---|---|---|
| `w:pageBreakBefore` on a bordered paragraph | box at the top of page 2 (border at 72.0) | one page | as Word |
| `w:pageBreakBefore` on the second of three bordered paragraphs | box closed on page 1 (bottom border), a new box on page 2 | one page, one box | as Word |
| `w:keepNext` on a bordered paragraph whose next paragraph does not fit | both on page 2 | box left on page 1 | as Word |
| `w:keepNext` on the last of two paragraphs in a box | the first stays on page 1, the box open; the last moves | both left on page 1 | as Word (after #1696 alone: both moved to page 2) |
| the same on the last of three, or the last two of three | the unkept ones stay on page 1; the kept ones move | all left on page 1 | as Word |
| `w:keepLines` on a four-line bordered paragraph | moves whole | as Word | unchanged |
| three lines, widow control on / off | moves whole / splits 2 + 1 with the box open | as Word | unchanged |

A bordered paragraph with `w:pageBreakBefore` now starts a box of its own, and the box carries its
first paragraph's page start and its last paragraph's keep. The paginator can split a box that
carries either (a box taller than a page must), and the part after the split keeps the keep. The
keep is the last paragraphs', not the box's: when the box and the block after it do not fit, the
paginator first splits the box before its trailing kept paragraphs, leaves the others on the page
with the box open, and moves only the kept ones (`tryFragmentParagraphGroup` with a head that must
not end in a kept paragraph). `w:keepLines` and `w:widowControl` are read per paragraph inside the
box and already matched. One shape still moves whole: a box whose first paragraph also keeps with
the next (`One` kept, `Two`, `Three` kept), where the split would have to look past the first keep.

**Shading.** Word fills a box to the inner edge of its border, through the `w:space` band, and
each paragraph's fill runs down to the next paragraph's first line, so the spacing between shaded
members is filled too.

| Case (fill, points) | Word | Docxodus before | Docxodus after |
|---|---|---|---|
| box, line at 103.5–119.5 | 102.5–120.5, border to border | 103.5–119.25, text width | 102.5–120.4, border to border |
| box with `w:space="4"` at the sides | 66.6–545.5 across | 72–540 | 68.0–544.0 |
| three shaded members, 14pt apart | one fill, gaps included | three bands, gaps white | one fill |
| top border only | from the border through its `w:space` | lines only | as Word |
| left and right borders only | to both borders | text width | as Word |
| left border only (`w:space="4"`) | stops 4pt short of the border | 4pt short | unchanged |
| left border with top or bottom, no right | vertical to the borders, 4pt short of the left one | lines only | as Word |
| one shaded member of three, or two fills in one box | that member's lines, the gap below it and the `w:space` beside it | its lines only | as Word |
| no border | lines only | lines only | unchanged |

**Inside the box.** One model accounts for the shading rows above, the position of a `w:between`
rule and what a page break leaves. Word treats each paragraph of a box as a slab. The slabs touch:
one runs from the border, or the slab above, down to the next paragraph's first line, and from side
border to side border, and it is filled with that paragraph's shading. Measured with a 16pt line
whose top is at 103.5 (text 14pt below "Open", a 0.5pt border, `w:space="1"`), fills in points:

| Two paragraphs in a box | Upper fill | Lower fill |
|---|---|---|
| 14pt after / 14pt before, red then blue | 102.5 to 133.6 (its line and all 14) | 133.6 to 150.5 |
| 5pt after / 20pt before | 102.5 to 124.6 (its line and its 5) | 124.6 to 156.5 (the other 15, then its line) |
| 20pt after / 5pt before | 102.5 to 139.6 (its line and all 20) | 139.6 to 156.5 |
| 5 / 20 with `w:between` | 102.5 to 125.5 (5, then the rule's `w:space`) | rule at 125.5 to 126.0; fill 126.0 to 159.1 (`w:space`, the other 15, its line) |
| 20 / 5 with `w:between` | 102.5 to 140.5 | rule at 140.5 to 141.0; fill from 141.0 |
| only the upper one shaded | 102.5 to 133.6 | none |
| only the middle one of three shaded | | 133.6 to 163.6: its line and the 14 below it |

So a paragraph owns its space after, and of its space before only what exceeds the space after
above it. That is CSS padding. `CreateBorderDivsCore` therefore writes the spacing between the
paragraphs of a box as their padding: each paragraph's space after as `padding-bottom`, and
`max(0, before - after)` as the next one's `padding-top`, below the rule it may draw. The box
keeps its own `w:space` as its padding, one length beside its border, which keeps the text edge
exact (#1126). A paragraph that paints at an edge of the box, with shading or a `w:between` rule,
reaches through that band with a negative margin and as much padding: the first paragraph at the
top, the last at the bottom, every shaded or ruled one at the sides. Each paragraph's own
`background` then fills exactly Word's slab, shared or not, and the earlier rule that moved a
shared fill onto the box is gone. An unshaded, unruled paragraph keeps the margins it had. Word
does not fill the `w:space` band of a left border when the box has no right border (fill from 70.6
with the border at 66.1, with or without top and bottom borders), so no fill reaches into that
band; a `w:between` rule still crosses it to the border (66.6 to 541.5).

At a page break the slab above keeps its space after on the first page (side borders run through
it) and the next page starts with the paragraph's text at the top margin: its share of the space
before is dropped, as an unbordered paragraph's is. Word does this by sliding the slab up, so it
paints the dropped 15pt of fill, and a `w:between` rule above it, in the top margin (fill from 57.0
and the rule at 57.0 on a page whose text starts at 72.0). Docxodus puts the text where Word does
and draws the rule at the top of the text area instead. The converter marks that share of the
padding with `data-docx-space-before` and `splitParagraphGroup` takes it off the paragraph that
starts a page. It also takes the space after off the last paragraph before the break, so that
space need not fit on the page, as it need not when it is a margin.

Remaining differences: Word's fill and rule in the top margin just described; before a break
Docxodus ends the side borders at the last line where Word runs them through the space after; a
box whose first paragraph also keeps with the next still moves whole; a ruled, shaded
paragraph in a box with a left border and no right one fills the 4pt band beside the left border
(Word leaves it white); and Word also fills the gap between consecutive shaded paragraphs that
have no border (102.0 to 132.0 for a 16pt line with 14pt after), where Docxodus fills their lines
only.

Tests: `BorderedParagraphBoxTests` and `npm/tests/export-bordered-paragraph-spacing.spec.ts`.

## Footnotes: the note number is a run of the first paragraph, and spacing after stops at the margin (issue #1130)

**Status:** Docxodus matches LibreOffice; Word not yet captured (October 2026)

In OOXML a note's number is the `w:footnoteRef` run at the start of its first paragraph, so that
paragraph's indentation and spacing govern the number's line too:

```xml
<w:footnote w:id="1">
  <w:p>
    <w:pPr><w:ind w:left="360" w:hanging="360"/><w:spacing w:after="120"/></w:pPr>
    <w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>
    <w:r><w:t xml:space="preserve"> A note long enough to wrap onto a second line…</w:t></w:r>
  </w:p>
</w:footnote>
```

Measured with LibreOffice 25.8.7.3 on `TestFiles/NVCA-Model-COI.docx` (FootnoteText: 10 pt Times New
Roman, 6 pt after) and on two single-paragraph notes with `w:spacing w:after="120"`:

| | Word | LibreOffice 25.8.7.3 | Docxodus before | Docxodus after |
|---|---|---|---|---|
| Hanging-indented note, wrapped lines | Not yet captured | Start at the indent | Start at the band edge | Start at the indent (18 pt) |
| Number of a note split across pages | Not yet captured | Once, on the citing page | Once | Once |
| Gap between consecutive single-paragraph notes | Not yet captured | 6 pt (top-to-top 17.5 pt at an 11.55 pt pitch) | 0 | 6 pt |
| Spacing after the note area's last paragraph | Not yet captured | Not reserved: the last line ends on the bottom margin (720 pt) | Reserved only when the last note had several paragraphs | Not reserved (last line ends at 719.3 pt) |

Docxodus used to render the number beside the note text and force the first paragraph
`display: inline` to share its line; an inline paragraph ignores its own margins and text-indent.
`AddNoteNumberToFirstParagraph` in `WmlToHtmlConverter.cs` now puts the number inside the first
paragraph, and the generated rule
`.page-footnotes .footnote-item:last-child .footnote-content p:last-of-type` drops only the last
paragraph's spacing after. Word's treatment of that trailing spacing needs a Word capture.

---

## Paragraph borders on a right-to-left paragraph stay on their physical sides (issue #1154)

`w:ind`'s `w:left`/`w:right` on a `w:bidi` paragraph mean start/end: the leading indent moves to the
right. `w:pBdr`'s `w:left`/`w:right` do not move. ISO/IEC 29500-1 says the left paragraph border
"shall be displayed on the left side of the page around the specified paragraph. This shall not
change based on the paragraph direction" (quoted in the
[SDK's `LeftBorder` remarks](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.leftborder)).
The `RightBorder` remarks say the same of `w:right`. The only documented swap is the
`w:swapBordersFacingPages` compatibility setting, which swaps them on odd-numbered pages when the
document also uses `w:mirrorMargins` and `w:evenAndOddHeaders`.

```xml
<w:p><w:pPr><w:bidi/>
  <w:pBdr>
    <w:left w:val="double" w:sz="24" w:space="4" w:color="C0392B"/>
    <w:right w:val="single" w:sz="4" w:space="4" w:color="1F4E79"/>
  </w:pBdr>
  <w:ind w:start="1440" w:end="360"/>
</w:pPr><w:r><w:t>Right to left paragraph.</w:t></w:r></w:p>
```

| | Thick double (`w:left`) | Thin single (`w:right`) | Indents |
|---|---|---|---|
| ISO/IEC 29500-1 | left | right | start 72pt on the right, end 18pt on the left |
| LibreOffice 25.8.7.3 | left | right | mirrored, as the spec says |
| Docxodus | left | right | mirrored (issue #1129) |
| Word | not yet measured | not yet measured | |

Docxodus already behaved this way; `RightToLeftParagraphBorderTests` pins it. `CreateBorderDivs` in
`WmlToHtmlConverter.cs` writes each border on its own side and puts the leading and trailing indents on
the sides the paragraph's direction gives them, so each margin subtracts the outset of the border that
is physically on that side. A Word reference for this fixture would settle the last row.

### Mixed directions in one bordered group (issue #1155)

Consecutive paragraphs with identical borders and indents join into one box with `w:between` borders.
With unequal start and end indents, a left-to-right and a right-to-left paragraph have mirror-image
boxes, so they cannot share one.

| Two paragraphs, `w:ind w:start="720"`, second `w:bidi` | LibreOffice 25.8.7.3 | Docxodus before | Docxodus after |
|---|---|---|---|
| `w:end="720"` (equal) | one box, between border | one box | one box |
| `w:end="1440"` (unequal) | a box per paragraph, each mirrored | one box: one paragraph's indents on the wrong sides | a box per paragraph, each mirrored |

`BorderGroupKey` adds the direction to the key only when the box is not mirror-symmetric
(`BorderBoxIsMirrorSymmetric`), so grouping is otherwise unchanged. Word's grouping for this case has
not been measured.

## Exact-height rows: what the row hides (issues #1168, #1171)

An exact row (`w:trHeight w:hRule="exact"`) is as tall as its height, whatever its cells hold. A cell
can hide part of a line, a whole paragraph, and the border of a bordered group it cuts:

```xml
<w:tr><w:trPr><w:trHeight w:val="300" w:hRule="exact"/></w:trPr>
  <w:tc><!-- three paragraphs sharing one w:pBdr top+bottom group; 15pt holds one 11pt line -->
    <w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="8" w:space="1" w:color="FF0000"/>
      <w:bottom w:val="single" w:sz="8" w:space="1" w:color="FF0000"/></w:pBdr></w:pPr>
      <w:r><w:t>Alder clipped cell line.</w:t></w:r></w:p>
    <!-- Birch …, Cedar … with the same w:pPr -->
  </w:tc>
</w:tr>
```

| | Alder (fits) | Birch (cut) | Cedar (hidden whole) | Group's bottom border (below the row) |
|---|---|---|---|---|
| LibreOffice 25.8.7.3 | drawn | clipped; whole in the text layer | not drawn; not in the text layer | not drawn |
| Docxodus PDF export | drawn | clipped; whole in the text layer (#1140) | not drawn; in the text layer, after the visible text | not drawn (#1171; drawn below the row before) |
| Word | not yet measured | | | |

A header row (`w:tblHeader`) repeats at the top of each page the table continues on whatever its
`w:hRule` (reported for Word in issue #1171; not yet measured here). Docxodus repeated no header row,
whatever its rule, before that issue.

## A centered or bottom-aligned row taller than a page still splits (issue #1558)

`w:vAlign` does not stop Word from breaking a row across pages. A cell whose content is short is
aligned within the part of the row on the row's first page, not within the whole row:

```xml
<w:tr>
  <w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr><w:p><!-- ~90 sentences, about 4 pages --></w:p></w:tc>
  <w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr><w:p><w:r><w:t>Right</w:t></w:r></w:p></w:tc>
</w:tr>
```

| Case (Letter, 1in margins) | Word 2024 | Docxodus before | Docxodus after |
|---|---|---|---|
| `center`, row first on the page | 5 pages; the page-1 part runs 72.5pt to 711.9pt and "Right" sits at 381pt, centered in it | `Page 2 body content is clipped` | 5 pages; "Right" at 383pt |
| `bottom`, row first | "Right" at 688pt, the foot of the page-1 part | clipped | "Right" at 694pt |
| `center`, after half a page of text | the row starts on page 1 (part 528pt to 704pt) and "Right" is centered there (605pt) | clipped | starts on page 1; "Right" centered in that part |
| `top` (control) | splits | splits | unchanged |

Docxodus's row-content splitter (`splitTableContent` in `npm/src/pagination.ts`) had refused any
row with a non-top cell, so such a row fell back to the indivisible-block path and was clipped. The
splitter fills each cell's first part with what fits, so a short cell's content stays in the first
part, and each part's cells keep their CSS `vertical-align`. That is Word's placement, so the guard
was removed. Vertically merged cells and declared row heights keep their guard.
## Minimum-height rows taller than a page end at the foot of the body (issue #1558)

A row's `w:trHeight` without `w:hRule="exact"` is a minimum. When that minimum is taller than the
page body, Word does not split the row's empty height across pages, and it does not clip it at the
paper edge as it clips an exact row:

```xml
<w:tr><w:trPr><w:trHeight w:val="16000"/></w:trPr><!-- 800pt; Letter body is 648pt -->
  <w:tc><w:p><w:r><w:t>Left</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Right</w:t></w:r></w:p></w:tc>
</w:tr>
<!-- then <w:p>Closing line.</w:p> -->
```

Measured with Word 2024 (Range.Information and its own PDF; Letter, 1in margins, borders on):

| Case | Word 2024 | Docxodus before | Docxodus after |
|---|---|---|---|
| 800pt minimum, row first | 2 pages; row 72pt to 720pt with its bottom border at 719.6pt; nothing of it on page 2; Closing line at 72pt on page 2 | `Page 1 body content is clipped` | 2 pages; row 72.2pt to 719.5pt |
| same, after one line or 25 sentences | row moves to the top of page 2, ends at the body foot; Closing on page 3 | clipped | 3 pages, same placement |
| same, as the second row | first row on page 1, tall row alone on page 2 | clipped | 3 pages, same placement |
| 800pt exact (control) | row runs to 872pt, past the paper edge, no bottom border | 2 pages | unchanged |
| three 450pt minimum rows | one row per page; the empty height is never split | 3 pages | unchanged |

So Word caps a minimum at the body of the fresh page the row starts on. The paginator does the same
in `capMinimumRowHeights` (`npm/src/pagination.ts`): when an oversized table reaches
`trySplitSimpleOversizedTable`, each `atLeast` row whose empty clone is taller than the page's body
has its minimum lowered until it fits, both in its used style and in the `data-docx-source-row-height`
that the export's border layout recomputes fragment rows from. The table is then placed whole, or
split at rows as before. An exact row's `findOversizedExactRow` clip is unchanged.

When content makes such a row taller than a page, Word splits it and gives each page's part the same
minimum, capped at the page:

| Case (one paragraph of `w:br` lines, 12pt exact) | Word 2024 | Docxodus before | Docxodus after |
|---|---|---|---|
| 750pt minimum, 70 lines (840pt), `w:cantSplit`, after one line | row moves to page 2; lines 1-54 on page 2, 55-70 on page 3, whose part still fills the page; next paragraph on page 4 | `Page 2 body content is clipped` | 4 pages, same placement (break after line 53, as without a minimum) |
| same with no `w:trHeight` (control) | lines 55-70 on page 3, next paragraph right after them on page 3 | 3 pages | unchanged |
| 800pt minimum, ~30 wrapped sentences, row first | both parts fill their page; next paragraph on page 3 | clipped | 3 pages |
| 300pt minimum, ~30 sentences, after half a page | the row does not start in the 200pt left; it moves to page 2 and splits to page 3 | clipped | 3 pages |

`splitTableContent` had refused every row with a declared height. It now accepts `atLeast` rows: the
head and tail it builds are copies of the row, so both keep its minimum, which also stops a part
from starting in less room than the minimum. The cap leaves a quarter point of margin, since a part
filled exactly to it could otherwise round past the band. Exact rows keep their guard.

## Tables: nothing separates a table from the block above it (issue #1244)

Word starts a table's first row where the block above it ends. A paragraph's own after-spacing is the
only gap; with none (absent, zero or inherited as zero) there is no gap at all, and a table that
follows another table directly starts where that one ends. Compatibility mode 14 behaves the same.

```xml
<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>WillowBefore boundary.</w:t></w:r></w:p>
<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
  <w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid>
  <w:tr><w:trPr><w:trHeight w:val="360" w:hRule="atLeast"/></w:trPr>
    <w:tc><w:p><w:r><w:t>WillowCell content.</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
```

Distance from the paragraph's line to the first cell's line, in points, with exact 16pt lines and
18pt minimum rows. Word is a Word for the web PDF export (October 23, 2026; no build reported);
Docxodus is the HTML converter's output laid out by Chromium:

| Block above the table | Word | Docxodus before | Docxodus after |
|---|---:|---:|---:|
| paragraph, after-spacing absent | 16.0 | 23.5 | 16.0 |
| paragraph, `w:after="0"` | 16.0 | 23.5 | 16.0 |
| paragraph, `w:after="0"`, table with a 1pt top border | 17.0 | 24.25 | 16.75 |
| paragraph, `w:after="120"` | 22.0 | 22.0 | 22.0 |
| paragraph, `w:after="240"` | 28.0 | 28.0 | 28.0 |
| paragraph, after-spacing 200 inherited from `w:docDefaults` | 26.0 | 26.0 | 26.0 |
| paragraph, `w:after="0"`, compatibility mode 14 | 16.0 | 23.5 | 16.0 |
| another table (first cell to second table's first cell) | 18.0 | 25.5 | 18.0 |

The converter used to give a table a 7.5pt top margin of its own whenever the block before it was a
paragraph without after-spacing, or anything other than a paragraph, to "separate" them (#108). Word
has no such rule, so the margin is gone. A floating table's `w:tblpPr/@w:topFromText` still becomes its
top margin, except in the paginated view, which knows the table's place (see "Floating tables").

Three differences remain, none part of this fix:

- When the second of two adjacent tables has a top border, Word does not add the border's width between
  them: its first line is still 18.0pt below the first table's. The HTML converter's output adds 0.75pt.
- The PDF export previously merged already adjacent tables during its `final` review-profile
  projection, dropping the second table's own properties (#1341). Revision acceptance now records
  source boundaries and joins compatible tables only when resolution creates their adjacency. Final
  and original exports therefore retain each table's own properties. The Word measurements above
  remain the original plain-HTML comparison; the fix adds native and production-export regressions.
  An original #1341 benchmark fixture adds a reference-engine caveat: LibreOffice 25.8.7.3 loads
  adjacent 4,800/6,000-twip tables with left cell margins 0/720 as one two-row table using the second
  table's width and margin. A paragraph-separated control stays as two tables. The saved DOCX and
  rendered PDF both confirm the difference. The new LibreOffice reference therefore is not proof of
  Word's table-boundary semantics; benchmark eligibility and full pixel measurements are retained.
  Native and export regressions assert each source table's properties independently. No new Word
  capture is claimed for this fixture.
- Word gives the exact zero-height rows of `tables-row-height-exact-zero-borderless` and
  `tables-row-height-exact-zero-only` (docx-fidelity-bench) the height of their content. In the second,
  the paragraph after the table starts 58.5pt below the one before it: four 14.6pt lines, one for that
  paragraph and one for each row. The #1339 fix treats an exact zero as unconstrained, matching the
  native Word captures; positive exact heights retain #1168's clipping. See the detailed entry below.

- Code: `Docxodus/WmlToHtmlConverter.cs` (`ProcessTable`).
- Tests: `HtmlConverterBlockSiblingTests`, `HC056_TablePrecededByParagraph_HasNoImplicitTopMargin`,
  `npm/tests/export-table-boundary.spec.ts`; bench cases `tables-boundary-*` (core-v51).

## Tables: space between the cells (`w:tblCellSpacing`), and `outset`/`inset` borders

```xml
<w:tblPr>
  <w:tblW w:w="6000" w:type="dxa"/>
  <w:tblCellSpacing w:w="50" w:type="dxa"/>
  <w:tblBorders><!-- single, w:sz="6", on all six sides --></w:tblBorders>
  <w:tblLayout w:type="fixed"/>
</w:tblPr>
<w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="3000"/><w:gridCol w:w="1500"/></w:tblGrid>
```

| Renderer | Between two cells | Borders | Table width |
|---|---|---|---|
| Word | 5pt, twice `w:w` | a frame around the table, and a complete box around each cell | 300pt, the grid's total |
| LibreOffice 24.2 | none | one line shared by neighbours | 300pt |
| Docxodus before | none | one line shared by neighbours | 300pt |
| Docxodus | 5pt between rows; the drawn gap is up to a pixel smaller | as Word | 300pt |

`w:w` is the space on *one* side of a cell. Two cells, two rows, and an outer cell and the frame are all twice
that apart. The space is part of the grid: a middle column's cell is `2 × w:w` narrower than its `w:gridCol`, and
an outer column gives up another `w:w` and the frame's own width. A CSS column holds only its cells, so
`CreateColGroup` subtracts the same amounts, and the table keeps its width.

The Chromium the exporter is pinned to drops a fraction of `border-spacing`: 5pt is 6.67 pixels, drawn as 6, and
every row would sit 0.5pt too high. The converter writes whole pixels and puts the rest in each cell's bottom
padding, so the rows are as far apart as in Word and the gap itself is under a pixel smaller.

The table's `top`, `left`, `bottom` and `right` borders draw the frame. A cell's box comes from its own
`w:tcBorders`, else from `insideH` and `insideV`, on the outer sides of the table too. No two cells share a
border, so none of the rules for conflicting borders apply.

`w:tblCellSpacing` is allowed on the table, its style, and each row's `w:trPr`. HTML has one value for a table,
so the first row's value counts, else the table's (`Internal/TableCellSpacing.cs`). Rows with different values
in one table are not reproduced. Zero, negative, `auto` and `pct` values mean no space.

**`outset` and `inset`.** Word draws both as one line as wide as `w:sz` states, so `w:sz="6"` is a 0.75pt line.
LibreOffice draws two thin lines. Docxodus drew 4.5pt whatever the size, which moved the text of every bordered
cell; `BorderWidthInPoints` now uses the stated width, as for `single`.

### Tests

`Docxodus.Tests/TableCellSpacingRenderingTests.cs`, `npm/tests/export-table-cell-spacing.spec.ts`.

---

## Exact table rows: zero uses the content height (issue #1339)

`<w:trHeight w:val="0" w:hRule="exact"/>` is schema-valid, but Word for the web renders it at its
content height. It does not hide the row. Native PDFs captured on 2026-10-24 show this in borderless
and bordered rows, including a three-line cell. An exact row with its value omitted is likewise
unconstrained. Positive exact rows still clip: the separate Times New Roman control includes
one-twip empty rows and an 8pt row whose content exceeds its height. Those controls are not evidence
that an ordinary exact-zero row should disappear.

The [MS-OI29500 trHeight note](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5919e0bd-e6ce-477e-8d66-0e5282f5c506)
(Part 1 §17.4.80, note c) distinguishes the standard, which permits exact zero, from Word's authoring
restriction against that combination. It does not prescribe Word's reader fallback. The content-height
fallback here follows the observed native Word PDFs. Note d also describes Word's bottom-padding
addition to a positive exact height; this fix does not change that separate geometry rule.

`ProcessTableRow` parses the height once and emits a height constraint and exact-row clip only for a
positive value. Zero therefore reaches pagination and export as ordinary cell content, with no clip
that would remove its PageMap fragments or PDF text. A positive height consumed entirely by borders
or padding can still produce a zero-area clip; synthetic PageMap tests retain that distinction.

`TestFiles/ZeroExactRows/word-observations.json` pins the two Times New Roman source packages,
native PDF hashes, fonts, pages and observed words. Source bytes are unchanged and validate against
Open XML SDK 3.5.1 Microsoft365. The earlier two Liberation Serif fixtures were also captured; Word
substituted Times New Roman, so those PDFs are diagnostic evidence rather than eligible font-matched
references. The source-identical Word downloads did not normalize the zero height. Word exposed no
exact build number. The PDF and UI evidence remain in the durable per-issue fixture pack.

Tests: `TableRowHeightRuleTests`, `TableRowHeightUnitTests`, `npm/tests/export-exact-row.spec.ts`
and `npm/tests/page-map-exact-row.spec.ts`.

## Footnotes: how much of a page the note area takes (issue #1178)

Four shapes, Letter page, 1in margins (648pt of body), Times New Roman 12pt single-spaced body
(13.75pt line pitch), 10pt single-spaced footnote text (11.5pt pitch), one line per note paragraph
unless stated:

| Shape | Word reference PDFs, page 1 / page 2 | LibreOffice 25.8.7.3, page 1 / page 2 | Docxodus at 60% (before) |
|---|---|---|---|
| a: line 1 cites a 90-line note, then 60 body lines | 1 body line and 53 note lines, from y 110.5 to 720.1 (the bottom margin) / 15 body lines, the note's last 37 lines | 2 body lines, 52 note lines / 14 body lines, 38 note lines | 19 body lines, 33 note lines |
| b: 20 body lines, line 21 cites the 90-line note | 21 body lines, 29 note lines / **no body**, 55 note lines from y 87.9 to 720.1; body resumes on p3 beside the note's last 6 lines | 21 / 2 body lines, 52 note lines | 21 / 19 body lines |
| c: lines 1-40 each cite a 4-line note | 11 body lines, notes to 720.1 / 10 body lines | 11 / 10 | 8 / 8 |
| d: line 1 cites one 70-line wrapping paragraph | 1 body line / 22 body lines | 2 / 21 | 19 / 19 |

Word holds no share of the band back for body text. A note takes everything below the line that
cites it; a carried note that does not end on a page takes the page alone (b, page 2), and the
body resumes on the page where it ends. A keep-with-next heading follows the same rule: when the
carried note ends on a page without room for the heading and its paragraph, the note keeps the page
and the chain opens the next one (Word reference PDFs of three such shapes; LibreOffice leaves the
heading alone at the foot instead). LibreOffice keeps some body beside a running note and holds a
twentieth of the band for the body once the body is placed (issue #1119).

Three more shapes, same setup:

| Shape | Word reference PDFs |
|---|---|
| line 1 cites a note holding an 80-row one-column table | p1: the citing line and rows 1-51; p2: rows 52-80 and the following body |
| line 30 cites a note holding a 30-row table | p1: 30 body lines and rows 1-18; p2: rows 19-30 |
| line 1 cites a note that is one 54-line keep-lines paragraph (too tall beside its citing line, short enough for a fresh band) | p1: the citing line and 30 body lines, no note; p2: the note alone |

So Word splits a table in a note between rows, keeps the citing line visible above it, and moves a
note it cannot start beside its citation whole to the next page, even onto a page that cites
nothing.

In `npm/src/pagination.ts`, `MAX_FOOTNOTE_AREA_RATIO` is 1 and `noteBandLimit` never gives the band
more than the body already placed on the page leaves; a page whose carried continuation does not
end on it is finished before any body block is placed on it (`continuationRunsOn`); and
`splitTableAtRows` splits a note's table at row-group boundaries in both the first part's and
the continuation's split.

A fitting nested table in a note exposed a separate conversion defect (#1217): the required
unformatted `<w:p/>` after the inner table had a one-twip line box but contained a full-size
synthetic nonbreaking-space run. Its descendant box protruded from the note area, so delivered
PDF verification rejected it as clipped. `WmlToHtmlConverter` now skips that placeholder for
paragraphs marked as structural table ends and gives the empty paragraph a one-twip minimum
height. Its source anchor remains measurable; explicit paragraph formatting and ordinary blank
paragraphs retain their normal rendering. Oversized rows and nested note tables use the separate
content-splitting path below.

For oversized note tables (#1217), `splitNoteTable` first tries complete row groups, then fills
an ordinary row's cells in one measured note band. It keeps complete paragraphs and keep chains
where possible, and uses the existing range fragmenter or recurses into an inner table when a
child cannot fit. Both the citation page and carried continuations use this path. Repeated
headers and column widths survive, and shared fragment identity reconciliation keeps one editor
anchor while retaining canonical source geometry on each page.

The converter exposes `w:cantSplit` and declared row-height rules as row metadata, including when
CSS classes are generated. Rows with those constraints, vertical merges or non-top alignment
retain the indivisible fallback; a header alone is not split as ordinary data. These cases need
separate layout rules. No clipping check or export verification rule is relaxed.

With paragraph fragmentation disabled in the editor, an oversized kept note paragraph is deferred
to a note-only page (#1217). The continuation path places that indivisible block once and advances,
preserving later body text and note order. The read-only split/clip fallback stays separate; this
editor placement rule does not claim that Word clips an oversized kept paragraph.

With paragraph fragmentation enabled, oversized kept note paragraphs split without clipping once
their keep can no longer be satisfied. Their first placement depends on compatibility mode. Matched
Word for the web exports captured on 2026-10-25 change only the settings part and its package
declarations; the body, note, styles and page geometry stay unchanged:

| Source | Compatibility 15 | Compatibility 14 or omitted |
|---|---|---|
| Two body lines; the first cites one kept 21-line note; 400 x 320pt page, 10pt margins, 15pt exact lines | Both body lines on p1; note alone on p2/p3, split 19/2 lines | Citation and 18 note lines on p1; following body and last three note lines on p2 |
| Thirty body paragraphs; the first cites a kept 1,200-word note; Letter page, 1in margins | All body on p1; note alone on p2-p5 | Citation and note start on p1; note continues alone on p2/p3; body resumes beside the note's end on p4, finishing on p5 |

The paginator therefore preserves the whole-note deferral in mode 15. Older modes relax an oversized
keep beside a fresh citation. Both paths retain the safe-inline fragmentation checks, source
identities, and widow control: the default or explicit on preserves two trailing lines; explicit off
permits one. A kept paragraph reaching an empty continuation band is split there rather than clipped
as a whole. The converter carries compatibility mode on staging as well as the body, because
embedding complete HTML in a viewer discards the body tag.

The natural-height probe also needs enough precision: Times New Roman measured at 1000px
produces a ratio of 1.149, versus its 2355/2048 metric ratio of 1.149902. At 10000px the probe gives
1.1499. The earlier underestimate accumulates through a long note and can admit one extra line.
Four native 120-line controls, with the citation first or mid-page and modes 14/15, assert every
body/note label's page. Mode 14 starts 53 lines beside a fresh citation, then carries 55 per full
note band. Mode 15 defers the note, then carries 55 per full band. Fresh note-only fragments use
the same measured physical band as carried continuations; the fixed whole-note guard is not also
subtracted from an already measured fragment's space. Text visibility and export clipping checks
remain required. This fixes the separately observed read-only kept-note clipping failure; it does not establish the missing original carried-note
"no measurable fragment" reproducer from #1217.

For a keep-with-next heading followed by a kept citing paragraph (#1217), the read-only path
tries the chain on a fresh page once. If its note still cannot start beside it, the heading may
remain while the paragraph moves; on a fresh page, that paragraph may relax keep-lines and split
before the citation. A relaxed paragraph keeps at least two visible lines on each side unless
`w:widowControl` explicitly disables the rule. Source keep metadata and canonical identities are
retained. The editor's paragraph-fragmentation switch remains authoritative.

Dense chains also distinguish a carried tail from a note that has finished beside a citation on
the current page. After such a note, a later kept citing chain can remain while its whole note
is deferred. A note already continuing from this page closes that option. Following body text
waits until the page where a newly split note ends, preserving body and note order.

A stock separator is a rule on an otherwise empty line. Its font is assembled with the document
styles and its shell reserves one natural `1lh`, resolved by the existing unrounded line-height
pass. The rule retains its gap above note text, with the extra reserve above the rule rather than
an added blank paragraph below it. Missing reserved definitions receive the same default layout;
custom separator stories with authored content retain their converted content. The separator is
presentation and never adds a note number, editor anchor or PageMap source fragment.

## Footnotes: a continued note stays last, and notes keep their order (issue #1179)

Five shapes, Letter page, 12pt body, single-line note paragraphs except in D and E, whose note 1 is
a single 20-line keep-lines paragraph (Word reference PDFs, LibreOffice 25.8.7.3, Docxodus's
paginated view since issue #1178):

| Case | Shape | Word | LibreOffice | Docxodus |
|---|---|---|---|---|
| A | `cites A` (90-line note 1), `cites B` (1-line note 2), 30 body lines | note 1 splits on p1; `cites B` moves to p2, note 2 follows note 1's end there | same | as Word |
| B | `cites A` (150-line note), page break, `cites B`, `cites C` (1-line notes) | p2 holds only note 1's continuation, no body; `cites B` and `cites C` open p3, where note 1 ends and notes 2, 3 follow in order | `cites B` alone on p2 beside the continuation; notes 2, 3 on p4 after note 1 ends | as Word |
| C | `cites A` (220-line note), then eight citing lines with plain lines between | p2-p4 hold only the continuation; body resumes on p5, where note 1 ends, and notes 2-9 follow in order | `cites X2` on p2, only `plain2 2` on p3, `cites X3` on p4; note 1 ends on p5 and notes 2-9 start there | as Word |
| D | 40 filler lines, a paragraph citing note 1, `cites B` | the citing line moves to p2 with its note | same | same |
| E | 40 filler lines, a one-row table citing note 1, `cites B` | the table moves to p2 with its note and `cites B` | the table stays on p1; note 1 and note 2 go to p2, in order | as Word (#1217) |

All three keep a continued note last on its page and every note in citation order. While the
paginator still capped the note area at 60% (until issue #1178), Docxodus laid B and C out like
LibreOffice, with a citing line beside each continuation, and A with `cites B` beside the
continuation on p2 and note 2 after note 1's end on p3. Where Word and
LibreOffice differ, Word gives a page whose carried note runs on to the next page entirely to that
note (B, C; see the note-area entry for issue #1178), and moves a table whose note cannot start
beside it to the note's page (E).

For E, the citation-placement path also handles tables in either paragraph-fragmentation mode
(#1217). It reuses `splitTableAtRows` to leave complete earlier row groups on the current page,
without cutting vertical merges or leaving repeated headers alone. When no prefix fits, the
whole table moves only if the fresh body band can hold it and start its notes. The keep-chain path
still owns a preceding heading that keeps with the table. Captions and nested tables remain
indivisible. The existing `notes-keep-lines-note-in-table` benchmark and a new fitting-note control
check the delivered PDF, complete text inventory and note PageMap; synthetic browser tests also
cover merged rows, repeated headers, captions and oversized-note progress.

The Docxodus rule is `laterNotesClosed` in `PaginationEngine.flowToPages`
(`npm/src/pagination.ts`): a page closes to new notes once one of its notes continues
(`nextPageContinuation`) or a note cited on it is deferred (`deferredFootnoteIds`), and
`prepareCurrentContinuation` moves the notes deferred to a page on with a carried note that runs on
again; `finishPage` hands them back when the last body page lets the carried note end.

## A linked text-box story longer than its frames: Word hides the rest (issue #1558)

```xml
<!-- frame 1 (144pt x 72pt, a:noAutofit) owns the story -->
<wps:txbx id="37"><w:txbxContent><w:p><w:r><w:t>Alder000 … Alder199</w:t></w:r></w:p></w:txbxContent></wps:txbx>
<!-- frame 2 (same size) continues it -->
<wps:linkedTxbx id="37" seq="1"/>
```

| Fixture (Word 2024, its own PDF) | Word | Docxodus before | Docxodus after |
|---|---|---|---|
| one 200-word paragraph, two frames | frame 1 shows Alder000-007, frame 2 Alder008-015; the rest is not drawn; no error | `Linked text-box content does not fit its declared continuation frames` | frames show Alder000-017; the rest is clipped in frame 2; `linked_textbox_overflow` warning |
| five 6-word paragraphs, two frames | Alder000-013 shown; paragraphs 4 and 5 not drawn | same failure | Alder000-015 shown; paragraphs 4 and 5 hidden, each with `source_text_clipped` |
| three 4-word paragraphs (control) | all 12 words shown | exports | unchanged, no warning |
| a single fixed box with the 200 words (control) | 8 words shown, the rest hidden | exports | unchanged |

Word treats the chain's last frame like a single fixed text box: what does not fit is hidden.
Docxodus had refused the document because a partly visible paragraph still has a PageMap fragment,
so the map alone cannot show that its end is hidden. `flowLinkedTextBoxes` (`npm/src/pagination.ts`)
now appends the rest of the story to the last frame and marks it `data-docx-textbox-overflow`; the
PageMap admits a paragraph wholly outside that frame (`hiddenPastLinkedStoryEnd`), and the export
names the first hidden paragraph in a `linked_textbox_overflow` warning. The one- or two-word
differences in how much each frame holds are line-fitting differences, not part of this rule.

## Splitting a paragraph: the new paragraph mark ends the first half (issues #1297, #1298)

Word's tracked Enter marks the pilcrow that now ends the text *before* the cursor as inserted.
`TestFiles/RP/RP006-Inserted-Paragraph-Mark.docx` shows the shape:

```xml
<w:p>
  <w:pPr><w:rPr><w:ins w:id="0" w:author="Eric White" w:date="2017-03-24T21:58:00Z"/></w:rPr></w:pPr>
  <w:r><w:t xml:space="preserve">Video provides a powerful way to help you prove your point. </w:t></w:r>
</w:p>
<w:p><w:r><w:t>When you click Online Video, …</w:t></w:r></w:p>
```

So the original mark goes on ending the second half, together with what belongs to the mark
alone: its own revision (`w:pPr/w:rPr/w:ins` or `w:del`) and, for a paragraph that ends a section,
the section's `w:sectPr` (a copy on the first half would add a section). Ordinary paragraph
properties apply to both halves.
Rejecting an inserted mark joins its paragraph into the next one. Which paragraph's properties
the joined paragraph keeps differs between implementations:

| Reject an inserted mark between P1 (`jc=center`, mark inserted) and P2 (`jc=right`) | Joined paragraph keeps |
|---|---|
| Word | unmeasured: RP006 and RP008 have the same properties on both sides, so they cannot tell |
| LibreOffice (measured in review with the repository's headless listener) | P1's `w:pPr` (`center`) |
| Docxodus (`RevisionOps.MergeParagraphWithNext`; `RevisionProcessor`'s coalescing takes the last member's `w:pPr`) | P2's `w:pPr` (`right`) |

The split design gives the same answer either way. The first half keeps the original paragraph's
properties, the ones LibreOffice keeps. Whatever the split changed on the second half, the one
Docxodus keeps, is recorded as the editor's own property change, which reject-all undoes. So on
every row of issues #1297 and #1298, reject-all gives back the original paragraph in both.

| Split of a paragraph whose mark Alice inserted | Mark revision on | Reject everything |
|---|---|---|
| Copied onto both marks (Docxodus before #1297) | both, one shared `w:id` | ambiguous; nothing resolves individually |
| Left on the first half's new mark | first half | undoes the user's untracked split, keeps Alice's break |
| On the second half's original mark (Docxodus now) | second half | keeps the untracked split, removes Alice's break |

The same rule explains Enter at the end of a heading: the empty second paragraph holds the
heading's original mark in the heading's next style. Rejecting Alice's insertion of that mark
joins the empty paragraph into the following one, and the heading keeps its style. Under
tracking, Docxodus records whatever the split changed on the second half (the page break left
on the first half, the next style, the dropped mark formatting) as the editor's
`w:pPrChange`/`w:rPrChange`. Rejecting everything then restores the original paragraph's
properties. A pending property change the paragraph already had keeps its baseline instead, and
it survives the next-style rebuild for that reason; otherwise the editor's change would record the
heading as the baseline, and reject would keep the heading that the pending change should undo.

Code: `DocxSession.SplitParagraph`, `TrackSplitOffProperties`, `RemoveMarkOwnedProperties`.
Tests: `DocxSessionClonedRevisionTests` (RID003, RID004, RID007, RID010, RID011, RID020, RID022).

## A story's last paragraph mark cannot be deleted or inserted

A deleted paragraph mark means that the paragraph's text joins the paragraph after it; an inserted mark means the same
when it is rejected (ECMA-376 Part 1, 17.13.5.15 and 17.13.5.20). The last mark of a story (the body, a table cell, a
header, a footer, a note or a text box) has no paragraph after it, so it can do neither. When only one document has the
last paragraph, a comparison has to put the revision on the mark *before* it. The original ends "Opening line.",
"Closing line." and the revised document ends "Opening line.":

```xml
<!-- Before: the last mark is deleted -->
<w:p><w:r><w:t>Opening line.</w:t></w:r></w:p>
<w:p>
  <w:pPr><w:rPr><w:del w:id="1" w:author="Docxodus" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>
  <w:del w:id="2" w:author="Docxodus" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>Closing line.</w:delText></w:r></w:del>
</w:p>

<!-- After: the mark between the two paragraphs is deleted -->
<w:p>
  <w:pPr><w:rPr><w:del w:id="1" w:author="Docxodus" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>
  <w:r><w:t>Opening line.</w:t></w:r>
</w:p>
<w:p>
  <w:del w:id="2" w:author="Docxodus" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>Closing line.</w:delText></w:r></w:del>
</w:p>
```

Paragraphs left after resolving every change (LibreOffice 24.2; not measured in Word):

| Change at the end of the body or a cell | LibreOffice, before | LibreOffice, after | Docxodus, before and after |
|---|---|---|---|
| Last paragraph deleted, accept all | an extra empty paragraph | exactly the revised document | exactly the revised document |
| Last paragraph added, reject all | an extra empty paragraph | exactly the original | exactly the original |
| Three paragraphs deleted or added | an extra empty paragraph | exact | exact |
| A paragraph moved to or from the end | an extra empty paragraph | exact | exact |

The last mark stays live, so its paragraph takes the properties the accepted document's last paragraph has, and records
the original's last paragraph in `w:pPrChange` and `w:rPrChange` when they differ. Whichever of the two paragraphs an
application keeps after the join, both documents come back with their own properties.

Unchanged: endings that hold or follow a deleted or added table, which leave an empty paragraph in LibreOffice in either
form; endings inside a content control, which is not a story of its own; endings whose formatting differs in a way the
settings do not report (`TrackBlockFormatChanges` off, or a property outside those `ModeledOnly` compares), as the last
mark could not give it back; comparisons that keep the inputs' own pending changes (`PreserveInputRevisions`); and
`DocxDiff.Consolidate`.

- Code: `KeepStoriesLastMarks` in `Docxodus/Ir/Diff/IrMarkupRenderer.cs`, a pass over the finished stories.
- Tests: `OneSidedTail_*` in `Docxodus.Tests/DocxDiffGapArrangementTests.cs`.

## Merging paragraphs under tracking: the deleted mark and whose properties survive (issue #1313)

A tracked join (Delete at a paragraph's end, Backspace at the next one's start) is the inverse of
the tracked Enter above: the mark that ends the first paragraph is marked deleted, and both
paragraphs stay until review.

```xml
<w:p>
  <w:pPr><w:jc w:val="center"/><w:rPr><w:del w:id="7" w:author="Bob" w:date="…"/><w:b/></w:rPr></w:pPr>
  <w:r><w:t>First.</w:t></w:r>
  <w:ins w:id="8" w:author="Bob" w:date="…"><w:r><w:t xml:space="preserve"> </w:t></w:r></w:ins>
</w:p>
<w:p>
  <w:pPr><w:jc w:val="center"/>
    <w:rPr><w:b/><w:rPrChange w:id="9" w:author="Bob" w:date="…"><w:rPr/></w:rPrChange></w:rPr>
    <w:pPrChange w:id="10" w:author="Bob" w:date="…"><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr>
  <w:r><w:t>Second.</w:t></w:r>
</w:p>
```

Accepting the deleted mark joins the first paragraph into the second. The question is again which
paragraph's properties the joined paragraph keeps:

| Accept a deleted mark between P1 (`jc=center`) and P2 (`jc=right`), no property change recorded | Joined paragraph keeps |
|---|---|
| Word | unmeasured |
| LibreOffice | unmeasured |
| Docxodus (`RevisionOps.MergeParagraphWithNext`) | P2's `w:pPr` (`right`), the surviving mark's |
| Untracked `DocxSession.MergeParagraphs` | P1's formatting (`center`); P2's section boundary |

The tracked merge does not depend on the answer. It writes P1's properties onto P2 as the editor's
own `w:pPrChange`, and P1's mark formatting as the editor's `w:rPrChange` on P2's mark. The only
row the encoding needs is the one Docxodus measures: accepting everything gives P1's properties,
which is what an untracked merge gives. A consumer that keeps P1's properties on accept gives the
same result. Rejecting everything resolves the property changes and restores the mark, so both
paragraphs come back exactly. What belongs to P2's mark alone (its own revision, its section break)
is not touched, so a section break that P2 ends stays where it was.

A tracked merge whose first mark ends a section remains unsupported. An untracked merge removes
that boundary and keeps the second mark's entire `w:sectPr`, including its pending section-property
change, if present (#1350). Previously it kept the first boundary and discarded the second; merging
two paragraphs before the next section could silently make both sections use the final section's
layout. The first paragraph's other properties still survive. Word and LibreOffice section-boundary
behaviour has not been measured for this reproducer.

The copy of P1's properties is one value, so it cannot follow a pending change to them. Say Alice
centred P1 (`w:pPrChange`, before: `left`) and Bob then merges. Bob's copy is `center`. Reject
Alice's change and accept Bob's merge, and the joined paragraph comes out `center`, the formatting
Alice's rejection was meant to remove; rejecting her change first and then merging untracked gives
`left`. So a tracked merge is refused (`UnresolvedStructuralRevision`) while P1 or its mark has a
pending property change, whoever made it. A pending change on P2 is refused too: the merge would
fold its own change into it, so one revision would record two edits, and a change of Alice's the
merge took back to its baseline would simply be gone. The one exception is the editor's own change
that the merge takes back to its baseline, the Enter-then-Backspace case, which is resolved.

Code: `DocxSession.MergeParagraphs`, `RefuseTrackedMerge`, `TrackMergedProperties`.
Tests: `DocxSessionTrackedEditGapTests` (`TrackedMerge_*`, `TrackedSplitThenMerge_*`,
`TrackedEnterAfterAHeadingThenBackspace_*`).

## Accepting a deleted paragraph mark: pending format changes

Two things stand beside a deleted paragraph mark that a reviewer decides separately: a format change of the paragraph
the mark ends, and one of the paragraph it joins. Word 2016 writes the second kind itself. In
`TestFiles/RP/RP040-Deleted-Paras-at-End.docx` everything after the first paragraph was deleted with tracking on. The
mark in front of the deleted paragraphs is deleted, the document's last mark is not, and each deleted paragraph has a
`w:pPrChange`, here one that changes nothing:

```xml
<w:p>
  <w:pPr><w:rPr><w:del w:id="0" w:author="Eric White" w:date="2017-03-29T10:04:00Z"/></w:rPr></w:pPr>
  <w:r><w:t>Video provides a powerful way to help you prove your point.</w:t></w:r>
</w:p>
<!-- one more paragraph like the next, with its mark deleted too -->
<w:p>
  <w:pPr><w:pPrChange w:id="4" w:author="Eric White" w:date="2017-03-29T10:04:00Z"><w:pPr/></w:pPrChange></w:pPr>
  <w:del w:id="5" w:author="Eric White" w:date="2017-03-29T10:04:00Z"><w:r><w:delText>You can also type …</w:delText></w:r></w:del>
</w:p>
```

`DocxDiff` writes the same shape where a rewritten ending has other formatting.

**What is one change.** The `w:pPrChange` is stored between the mark and the text, but it is a property of the paragraph
and not a place in the text. `DocxSession.ListRevisions` therefore lists the mark and the text as one deletion (or
insertion) with the format change as an entry of its own; before, RP040 had five entries and now has three. LibreOffice
24.2 also has one deletion and the format change beside it. The same holds for the `w:rPrChange` of the paragraph's mark.
Every other revision between two pieces (a run's format change, a numbering or section revision) still ends the entry, so
the ids of those shapes are what they were.

**What accepting the deletion keeps.** Accepting only the deleted mark of P1 joins P1 into P2, and the joined paragraph
has P2's properties. P1's pending change used to go with P1, so nobody could reject it any more:

```xml
<w:p>
  <w:pPr><w:jc w:val="right"/><w:rPr><w:del w:id="1" w:author="A" w:date="…"/></w:rPr>
    <w:pPrChange w:id="2" w:author="A" w:date="…"><w:pPr><w:jc w:val="center"/></w:pPr></w:pPrChange></w:pPr>
  <w:r><w:t>head</w:t></w:r>
</w:p>
<w:p><w:pPr><w:jc w:val="right"/></w:pPr>
  <w:del w:id="3" w:author="A" w:date="…"><w:r><w:delText>tail</w:delText></w:r></w:del></w:p>
```

| Accept only the deletion, then reject what is left | Word | LibreOffice 24.2 | Docxodus before | Docxodus now |
|---|---|---|---|---|
| P1 `right` (was `center`), P2 `right` | unmeasured | `center` | `right`, nothing left to reject | `center` |
| P1 `right` (was `center`), P2 `left` | unmeasured | `center` (it keeps P1's properties) | `left`, nothing left to reject | the same |

The change moves to the joined paragraph, with its id, under these rules. They apply to `w:pPrChange` and to the mark's
`w:rPrChange`, each on its own:

- **P1 and P2 have the same current properties.** (The marks of a numbering revision are not properties.) If they differ,
  P1's formatting, old and new, goes with its mark as before. The joined paragraph has P2's properties, which nobody
  reached from P1's old ones, so moving the change there would put a change in its author's name that they did not make.
- **Some of P1's text is left.** If accepting the deletion removes the whole paragraph, nothing is left for its change to
  be about, and P2 did not change.
- **P2 has no change of its own, or none of its text is left.** A paragraph can hold one change of each kind. If P2's
  text stays, P2's own change stays. If only P1's text is left, P1's change takes its place: P2's old formatting belonged
  to the paragraph that was deleted.

Rejecting an *inserted* mark joins two paragraphs in the same way, but moves nothing. The original document never had that
mark, so its formatting has no earlier state to go back to, and moving the change would make rejecting everything differ
from the original. Nor does accepting the deletion of a mark that is still a pending insertion.

- Code: `RevisionOps.BuildGroups`, `RevisionOps.KeepFormatChanges`.
- Tests: `DocxSessionRevisionTests` DS651 to DS658; `OneSidedTail_InEveryKindOfStory_*` for the shape a comparison writes.

## Splitting a paragraph inside a field's result (issue #1313)

```xml
<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF x </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Clause twelve</w:t></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> now</w:t></w:r></w:p>
```

Word lets a field's result span paragraphs: a table of contents is one field across many. But a
split at an offset inside "Clause twelve" splits the field's displayed result, not the field.
Before #1313, Docxodus put `begin`, the instruction, `separate` and "Clause" in the first paragraph,
and " twelve" with the `end` mark in the second. The same thing happened at offset 17, right after
the result. The `end` mark has no text, so it sits at offset 17 too, and every zero-width child at
the split offset moved to the second paragraph.

| Split at | Docxodus before | Docxodus now |
|---|---|---|
| 4 (before the field) | field whole in the second paragraph | same |
| 10 (inside the result) | field cut in two | refused, `UnsupportedInlineBoundary` |
| 17 (after the result) | field cut: `end` alone in the second paragraph | field whole in the first paragraph |

Only an offset strictly between a field's begin and end marks is refused, and only for a field
whose begin and end are both in the paragraph. A field that already runs across paragraphs is not
the paragraph's to keep whole, so a split inside it goes ahead. Word may write a mark in the same
run as text on the far side of an edge (`<w:r><w:fldChar w:fldCharType="end"/><w:t> now</w:t></w:r>`),
or inside the same hyperlink or tracked insertion as that text. A split at that edge first cuts the
run and each such container at the mark, as a text split cuts them, so the field stays whole on its
side. The check splits a copy of the paragraph and compares where each field's marks land, so a
field inside a tracked insertion or a hyperlink is covered as well; an edge inside a container a
split keeps whole (a content control) is refused like the inside.

Code: `DocxSession.SplitWouldCutAField`, `ParagraphFields`, `SeparateFieldMark`, `MoveInlineChildrenAfter`.
Tests: `DocxSessionTrackedEditGapTests` (`Split*Field*`).

## Hidden paragraph mark: which paragraph's keep properties govern the joined block (issue #1294)

A paragraph whose mark is hidden (`w:pPr/w:rPr/w:vanish`) is joined to the paragraph after it, the
usual run-in heading construction. Minimal reproducer (Letter page; headings repeated so the
sections sit at the end of a page):

```xml
<w:p><w:pPr><w:keepNext/><w:keepLines/><w:rPr><w:b/><w:vanish/></w:rPr></w:pPr>
  <w:r><w:t>Term.</w:t></w:r></w:p>
<w:p><w:pPr><w:keepLines/></w:pPr><w:r><w:t xml:space="preserve"> The clause text.</w:t></w:r></w:p>
```

Three such sections, with room for two on page 1 (benchmark case `paragraph-mark-hidden-run-in-keep`):

| | Section 1 | Section 2 | Section 3 |
|---|---|---|---|
| Behaviour Docxodus #1294 specifies | page 1 | page 1 | page 2 |
| LibreOffice 25.8.7.3 | page 2 | page 2 | page 2 |
| Word | pending: Word reference PDFs available here cannot adjudicate a hidden-mark join | | |
| Docxodus before the fix | chained onto page 2 as one group (the block took the heading's `keepNext`) | | |

**Rule.** The joined block takes `data-keep-with-next` and `data-keep-lines` from its last paragraph.
A heading's `keepNext` is satisfied by the text it runs into, so the closing paragraph's mark is the
one that governs what follows the block, including an explicit `keepNext`/`keepLines` off there.
`data-page-break-before`, which belongs to the block's start, still comes from the first paragraph.
This is the behaviour the issue specifies; it has not been checked against Word.

**Code.** `WmlToHtmlConverter.AddPaginationDataAttributes`, called from `ProcessParagraph` with the
first and last paragraph of the join. Tests: `HiddenParagraphMarkTests.RunInBlock_*`.

## Revisions: how Word prints All Markup with balloons (issue #1300)

**Reproducer.** Track one bold change and one indent change:

```xml
<w:p><w:r><w:rPr><w:b/><w:rPrChange w:id="1" w:author="Alice" w:date="2025-01-02T09:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t>buyer</w:t></w:r></w:p>
<w:p><w:pPr><w:ind w:left="720"/><w:pPrChange w:id="2" w:author="Alice" w:date="2025-01-02T09:00:00Z"><w:pPr/></w:pPrChange></w:pPr><w:r><w:t>Indented clause.</w:t></w:r></w:p>
```

Then print or save as PDF with All Markup and "Show only comments and formatting in balloons".

| | Word | Docxodus before | Docxodus now (`commentColumnPlacement: "balloons"`) |
|---|---|---|---|
| Paper | Source size. The page is shrunk beside a 3.7in grey area. | Margin column inside the page, or an extra panel beside it | As Word |
| Bold change | `Formatted: Font: Bold` balloon | Change bar; `title="Bold added"` | As Word |
| Indent change | `Formatted: Indent: Left: 0.5"` balloon | Change bar; `title="Paragraph formatting changed"` | As Word |
| Insertions and deletions | Inline | Inline | Inline |

**Measured from Word-printed All Markup PDFs.**

- **Shrinking.** Word shrinks the page as far as its text column's right edge plus the 266.4pt
  (3.7in) area, to the paper's width, at the nearest 1/600 zoom step. The shrunken page is centred
  on the paper's height. That position was corrected by issue #1559; the earlier text said it stood
  at the foot. The grey area starts 9pt right of the text column.
- **Balloons.**
  - The left edge is 31.6pt past the text column.
  - Borders are 0.5pt in the author's colour, with 3pt corners.
  - Balloons are 1pt apart.
  - Labels and wording use the Balloon Text style, else Segoe UI 9pt; comment text keeps its own
    font.
- **Leaders and marks.** Hairline leaders run along the anchor's line, then to the balloon.
  Formatting changes are marked with a small triangle.
- **Colours.** Authors take `#0078D4`, then `#D13438`. Comment authors are numbered on their own.
  The change bar sits 30pt left of the text.
- **One balloon per formatting revision.** Runs that share the wording and the recorded properties
  get a single balloon. A move to another level of the same list is undescribed. A tracked paragraph
  mark between two such runs ends the revision (reported from a Word print of a document whose
  tracked highlighting ran across paragraphs, some with tracked marks; not re-measured here). The
  mark stands at its paragraph's end, so the marks between the runs are the earlier run's own
  paragraph mark and those of whole paragraphs between them. The later run's paragraph mark follows
  the run and does not end the revision; Docxodus 14.2.0 ended it there and started a new balloon.

**Docxodus.** `Internal/WordFormatWording.cs` writes the wording, `npm/src/markup-balloons.ts` lays
the balloons out, and `docs/architecture/all_markup_layout.md` gives the design.

### Which balloon setting draws the markup area (issue #1552)

**Reproducer.** Issue #1552's `formatting-change.docx`: three Letter paragraphs, the middle one with one
tracked bold run and no comment. Controls: the same text with one tracked insertion, one tracked
deletion, or one comment. Printed from Word 2024 with All Markup, through Save as PDF and Print to PDF.

| Balloon setting (`View.MarkupMode`) | Bold change only | Insertion only | Deletion only | Comment |
|---|---|---|---|---|
| Show Revisions in Balloons (0) | Shrunk, `Formatted` balloon | Full size | Shrunk, `Deleted` balloon | Shrunk |
| Show All Revisions Inline (1) | Full size, change bar | Full size | Full size | Shrunk |
| Show Only Comments and Formatting in Balloons (2, a fresh Word's value) | Shrunk, `Formatted` balloon | Full size | Full size | Shrunk |
| Setting 2 with Show Markup > Formatting off | Full size, no change bar | Full size | Full size | Shrunk |

**Analysis.** Word's default draws the markup area for a formatting change, so Docxodus keeps that as
its default and adds the inline setting by name. Comments stay in balloons under every setting. A
document's own `w:revisionView w:formatting="0"` also turns formatting markup off for Save as PDF.

**Automation trap.** `ExportAsFixedFormat` reuses the layout of the last `PrintOut`. A changed
`MarkupMode` reaches it only after one print. Without that print, all three settings export alike.

| | Word | Docxodus before | Docxodus now |
|---|---|---|---|
| Bold change only, default setting | Shrunk, balloon | Shrunk, balloon | Unchanged |
| Bold change only, Show All Revisions Inline | Full size, change bar | Not selectable | `markupMode: "inline"`: full size, change bar |

**Docxodus.** `markupMode` on the paginator and the export (`npm/src/markup-balloons.ts`).

### Where the shrunken page sits, and how far it shrinks (issues #1559, #1577)

**Reproducer.** Issue #1577's `comment-balloon.docx` (one comment on 39 lines) and issue #1559's
`all-markup.docx` (one bold change), on Letter, A4, Letter landscape and 0.5in margins. Printed from
Word 2024 with All Markup, through Save as PDF and Print to PDF. A sweep over right margins and
over Tabloid, A5 and A4 landscape paper confirmed the rule (`all_markup_layout.md`, "Measured
sheets").

| Letter, 1in margins | Word | Docxodus before | Docxodus now |
|---|---|---|---|
| Zoom | 455/600 (0.7583) | 0.7589 (`612 / 806.4`) | 455/600 |
| Band above the shrunken page | 95.43pt | 180.2pt | 95.2pt |
| Band below it | 95.90pt | 10.8pt | 96.2pt |
| Markup area, left to right | 416.40 to 611.64 | 416.65 to 611.89 | 416.32 to 611.41 |
| Balloon text left edge | 436.87 | 437.40 | 436.87 |
| Balloon outline | 0.36pt (0.47pt before shrinking), radius 3pt | 0.57pt | 0.38pt |
| One-line Segoe UI balloon, before shrinking | 16.7pt | 15.0pt | 16.5pt |
| Body and balloon text | 9.10pt and 6.82pt | 9.11pt and 6.83pt | 9.10pt and 6.83pt |

**Analysis.** The zoom is the 1/600 step nearest the paper's width over the sheet's, as `round` and
not `floor`: a 1.5in right margin gives 476.64, printed as 477. The page is centred, not stood at the
foot, and the left margin plays no part. Print to PDF uses a slightly smaller step (449 on Letter)
with the page about 1pt in from the left. Word sets each balloon line at its fonts' own height. A CSS
border under one CSS pixel is drawn a whole pixel wide, which is why the old 0.5pt border printed
0.75pt.

**Docxodus.** `MarkupSheet` and `balloon()` in `npm/src/markup-balloons.ts`.

### When a page's balloons cannot all fit beside it

**Reproducer.** One Letter page of short paragraphs, each carrying a long comment, 25 of them. In the
measured document each comment filled eight lines of its balloon (about 430 characters), and one
comment ran to several paragraphs with empty ones between. Each comment's `w:date` (the author's
clock) differs from the UTC date the modern comment parts record:

```xml
<!-- document.xml, repeated for ids 0 to 24 -->
<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Section 1 applies to the transferred assets.</w:t></w:r>
  <w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>
<!-- comments.xml -->
<w:comment w:id="0" w:author="Ines Moreau" w:initials="IM" w:date="2025-06-11T16:05:00Z">
  <w:p w14:paraId="10000000"><w:r><w:t>Note 0: the warranty period … (a few hundred characters)</w:t></w:r></w:p>
</w:comment>
<!-- commentsIds.xml maps paraId 10000000 to durableId 20000000; commentsExtensible.xml: -->
<w16cex:commentExtensible w16cex:durableId="20000000" w16cex:dateUtc="2025-06-11T21:05:00Z"/>
```

`printOverflowFixture()` in `npm/tests/docx-print-overflow-fixture.ts` builds this document with
shorter comments (about six balloon lines each). Print it with All Markup and comments in balloons,
once with Save as PDF and once to a PDF printer.

| | Word, Save as PDF | Word, Print to PDF | Docxodus 14.2.0 | Docxodus since PR #1392 and PR #1393 |
|---|---|---|---|---|
| Which balloons are cut | Balloons stay whole from the top while the rest, each cut to one line, still fit at or below their own lines: 3 whole, 22 cut | Same | Lines come off the tallest balloon until the stack fits, so the longest comments all end part way | Word's rule; on the measured document 4 whole, see Residuals |
| A cut balloon | First line only, 16.1pt tall at 9pt, ending in a small white box with a hairline border holding `…` | Same box, reading `… [n]` | Lines cut from the tallest, ending in a text ellipsis | As Word |
| The rest of a cut comment | Printed nowhere | Printed in full on pages after the last, under a bar naming page, number, label, author and date | Printed nowhere | `balloonOverflow: "truncate"` (default) prints nowhere; `"appendix"` prints the full text as Print to PDF does, without Word's leaders (see Residuals) |
| The date in that bar | — | `w:date`'s digits, not the UTC date | — | As Word |

LibreOffice: not compared; it has no equivalent balloon print layout.

**Why.** Word gives the space to the earliest balloons, and keeps every balloon at or below its own
line rather than pulling the stack up to keep one more whole. It treats the full text as a printing
matter: the file-saving route drops it, the printer route appends it.

**Docxodus outside the measured case.**
- A stack the page could hold if pulled up from its foot is pulled up and printed whole, unchanged
  from 14.2.0. This is assumed, not measured: in the measured case the stack could not fit even
  pulled up.
- If even the cut balloons cannot fit, they run off the page's foot and are cut there. Such a balloon
  has no box, but `"appendix"` still lists its comment.
- Every cut balloon is reported in the export's `comment_balloon_truncated` warning.

**Residuals.**
- On the measured document Docxodus keeps 4 balloons whole where Word keeps 3. Measured on a host
  without Segoe UI and Times New Roman, the substitutes make an eight-line balloon 87.9pt tall
  against Word's 88.5pt. Four whole balloons then end 2.9pt above the page's foot, where Word's
  would end within about a point of it.
- `"appendix"` omits three things Word's Print to PDF also prints: a leader from each comment out
  past the paper's edge, a mark in the left margin, and a final page holding only the last leader.
  So Word's PDF has one more page.
- Not measured yet:
  - whether Word pulls up a stack that fits only that way;
  - what Word does when even its cut balloons cannot fit;
  - whether the appendix bar names the physical or the displayed page number;
  - whether page-count fields count the appendix pages (Docxodus counts only the document's own).

**Code.** `fit()` and `cutShort()` in `npm/src/markup-balloons.ts`, and `npm/src/balloon-appendix.ts`.
**Tests.** `npm/tests/markup-balloons.spec.ts` and `npm/tests/export-markup-balloons.spec.ts`; the
tests named for cut balloons, the pull-up case and the appendix.

## Comments in a footer or footnote (issue #1310)

OOXML permits a comment anchor outside the body. Docxodus preserves it under its documented
export contract, even though Word ignores these non-body anchors. Minimal
reproducer, a footer holding the range and its reference (the footnote form is the same markup inside
`w:footnote`):

```xml
<w:ftr><w:p>
  <w:commentRangeStart w:id="5"/><w:r><w:t>OakFooterLine Ledger copy.</w:t></w:r>
  <w:commentRangeEnd w:id="5"/><w:r><w:commentReference w:id="5"/></w:r>
</w:p></w:ftr>
```

| | Footer or footnote comment with a reference | The same range with no `w:commentReference` | Body comment with no reference |
|---|---|---|---|
| Word | Microsoft documents that these non-body anchor elements are ignored; no new capture | same documented restriction | no new capture |
| LibreOffice 25.8.7.3 | will not open the package: `soffice --convert-to pdf` reports "source file could not be loaded" | opens; draws no comment | opens; draws no comment |
| Docxodus before the fix | no highlight, marker or entry, in every comment mode; no export warning | the same | highlight and note |
| Docxodus now | highlight, marker and entry, as a body comment | highlight and note | unchanged |

**Analysis.** Microsoft's [commentReference implementation note](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/84a35ef3-9c12-4b59-ab4c-4a88f520d06c)
and [commentRangeStart note](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/64b95366-980f-4c75-9519-b745345ded9a)
say that OOXML permits these anchors but Word ignores them outside the body. Preserving their
content here follows Docxodus's export contract; it does not claim Word parity.
LibreOffice's failure is a load failure, not a rendering choice. It reproduces with the
reference run on its own (no range) and with a `CommentReference` character style; removing only the
reference run makes the package load. A comment with no reference has no annotation in LibreOffice,
so it prints nothing even in the body. Docxodus lost the comment because its comment state was
attached to the body's part only; a range in another story found none.

**Code.** `WmlToHtmlConverter.ConvertToHtml` annotates a per-story `CommentTracker` onto every story
root and each individual note; `npm/src/pagination.ts` places a footer comment's margin note.
The nearest tracker scopes open ranges to one note, so an open range cannot highlight its peer.
A rendered range without a reference also keeps its entry when another story contains a real
reference; selecting only reference-mark IDs previously discarded that note.

**Validation.** Open XML SDK 3.5.1 reports `Sem_MissingReferenceElement` for permitted non-body
comment anchors even when the matching comment exists in the main document's comments part.
The SDK disallows adding that comments part directly to a header/footer. Tests retain only this
bounded semantic finding for these four story part types and verify every target id against the
actual comments part; all other validation errors fail. This does not suppress renderer or export
warnings. Benchmark metadata retains each SDK finding verbatim. Design:
`docs/architecture/comment_rendering.md`, "Comments outside the body". Tests:
`StoryCommentRenderingTests`, `HtmlConversionEditorRenderTests.HER007`,
`npm/tests/export-story-comments.spec.ts`. The paired fidelity-bench story cases use the range-only
form, because the LibreOffice reference track cannot open the other.

## Section Breaks

### Rejecting an inserted paragraph does not necessarily remove its section boundary

During #1534 verification (2026-11-03), an independently authored opening section used
paragraph insertion markers on its text and boundary carrier:

```xml
<w:p>
  <w:pPr><w:rPr><w:ins w:id="1" w:author="Bench"/></w:rPr>
    <w:sectPr><!-- empty running-story reference and page geometry --></w:sectPr>
  </w:pPr>
  <w:ins w:id="2" w:author="Bench"><w:r><w:t>Close the preparation checklist.</w:t></w:r></w:ins>
</w:p>
```

The input ends with a retained section. This schema-valid markup produces different rejection results:

| Resolver | Observed result |
| --- | --- |
| Docxodus `RevisionProcessor.RejectRevisions` | Removes the inserted paragraph and its boundary; one section remains. |
| LibreOffice 25.8.7.3 | Keeps an empty boundary paragraph and two sections, with extra running-story bindings. |
| Word Online, Playwright UI Reject All Changes | Keeps an empty first section and blank first PDF page. The downloaded DOCX has two sections and no insertion/deletion markers. |
| Word 2024 desktop (16.0.20326), `Revisions.RejectAll` on every story range by COM | On a Docxodus redline of the same shape (#1757: two inserted opening sections, then twelve deleted ones, 2026-11-14), removes both inserted boundaries; the twelve original sections remain, each under its own restored header, with no empty first section. |

This is evidence about the authored markup, not native Word Compare output. An inserted
paragraph mark is insufficient to claim native section-boundary reversibility. The #1534
story-alignment fix does not change that representation: `IrMarkupRenderer` carries the
section properties with their paragraph, while `RevisionProcessor` removes the inserted
paragraph on rejection. No native-boundary fix is claimed here. The independent benchmark
keeps exact package endpoints and review-story text mandatory, and explicitly excludes the
two LibreOffice rejection measurements that fail authored calibration. See the
[authored fixtures and native capture evidence](https://github.com/JSv4/docx-fidelity-bench/tree/main/docs/results/inserted-section-stories).

### A deleted section keeps its own header unchanged in a comparison

Issue #1757 (2026-11-14). The original has three sections, each with its own default header
(`Quarry ledger 1`…`3`); the revision replaces the whole body with two sections of unrelated text,
each with its own header (`Kiln register 1`, `2`), so the comparison deletes section breaks and
inserts others:

```xml
<!-- original: three bodies like this, each sectPr naming its own header part -->
<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rQuarry1"/>…</w:sectPr></w:pPr>
  <w:r><w:t>Masons split granite blocks at the northern quarry face…</w:t></w:r></w:p>
```

| Engine | Header of a section that holds only deleted text | After Reject All |
| --- | --- | --- |
| Word 2024 desktop (16.0.20326), `Application.CompareDocuments`, headers compared | The original section's header, with no revision marks | Every original header in place |
| Docxodus before the fix | The next original section's header, beside the revision's last header (fields included) | Sections 1–2 under the headers of sections 2–3 |
| Docxodus after the fix | The original section's header, unchanged | Every original header in place |

A section that holds only deleted text disappears on accept, so its header has nothing to change
to: only reject reads it. `IrEditScriptBuilder.BuildOneHeaderFooterScope` therefore pairs such a
review section with no revised story at all. It shares the output of any pair that already holds
the same original story (whose rejected text is that story), or else keeps the original's part
unchanged, rather than marking the story deleted. Marking it deleted would need a copy of the part
whenever another section shares it.

### A section that inherits its header loses it when the break it inherits from is accepted away

Issue #1805 (2026-11-21). A section break holds the properties of the section it ends, and a section with no
`w:headerReference` of its own for a story shows the story of the section before it (ECMA-376 Part 1, `w:headerReference`). In
the original below, the first paragraph's break names header `rStory` and the last section names none, so both
sections show it:

```xml
<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rStory"/>…</w:sectPr></w:pPr>
  <w:r><w:t>The night train leaves the depot after the signal check.</w:t></w:r></w:p>
<w:p><w:r><w:t>Porters load the mail vans before the last whistle.</w:t></w:r></w:p>
<w:sectPr>…</w:sectPr>  <!-- no reference: inherits rStory -->
```

The revision keeps both paragraphs in one section whose break names the header. A comparison draws the first
paragraph as the original's copy, with its break, deleted and the revision's copy inserted. Header references
cannot be tracked, so the redline's last break must name the story itself: accepting removes the deleted copy and
its break, and the last break is then the only one left.

| Engine | Accept All of a redline whose last break names the story | Accept All of one whose last break names none |
| --- | --- | --- |
| Docxodus `RevisionProcessor.AcceptRevisions` | One section, with the header | One section, no header |
| LibreOffice 25.8.7.3 | Keeps an empty first paragraph and its break: two sections, each with the header | The same: two sections |

Docxodus before the fix wrote the second kind of redline (`IrEditScriptBuilder.MatchSectionBoundaries` stopped
mapping sections for such a paragraph, so no story was bound to the last break), and accepting it left the document
without a header. LibreOffice keeps the deleted paragraph's break on Accept All whichever redline it opens, the
counterpart of its keeping an inserted paragraph's break on Reject All above, so it cannot tell the two apart; the
[fidelity-bench cases](https://github.com/JSv4/docx-fidelity-bench) for this issue declare LibreOffice's accepted
comparison ineligible and keep its rejected one. Word was not measured.

## Contributing

When adding new corner cases to this document:

1. **Provide a minimal reproducer**: Include the relevant XML snippets and a description of how to reproduce
2. **Document all renderers**: Test in Word, LibreOffice, and Docxodus
3. **Reference the spec**: Link to relevant ECMA-376 sections
4. **Identify the code**: Point to the specific Docxodus files/functions involved
5. **Propose a fix**: If possible, outline how the issue might be resolved

### Different default paragraph style IDs in a comparison

A style's display name does not establish its identity. Two packages can each name their default
paragraph style `Normal`, while giving it different IDs and different fonts or spacing. An implicit
paragraph uses its own package's default; copying it into a left-based comparison without an
explicit reference would select the left default in both revision views.

Minimal synthetic inputs have identical `<w:p><w:r><w:t>Jade beacon remains bright.</w:t></w:r></w:p>`
content, and these distinct default definitions:

```xml
<!-- Original -->
<w:style w:type="paragraph" w:default="1" w:styleId="BaseText">
  <w:name w:val="Normal"/><w:pPr><w:spacing w:after="0" w:line="240"/></w:pPr>
  <w:rPr><w:rFonts w:ascii="DejaVu Sans"/><w:sz w:val="20"/></w:rPr>
</w:style>
<!-- Revised uses FreshText, DejaVu Serif, size 28, after 360, line 360. -->
```

| View | Word | LibreOffice | Docxodus before #1050 | Docxodus after #1050 |
|---|---|---|---|---|
| Accepted font / size / after / line | Not measured | Not measured | Sans / 20 / 0 / 240 | Serif / 28 / 360 / 360 |
| Rejected font / size / after / line | Not measured | Not measured | Sans / 20 / 0 / 240 | Sans / 20 / 0 / 240 |

`IrMarkupRenderer` retains the left default definition, imports the revised definition without its
package-wide default flag, and adds `w:pStyle` to revised implicit consumers. A paired paragraph's
`w:pPrChange` archives its original reference (or its absence). Acceptance keeps the revised
reference; rejection restores the original selection. Insertions and move destinations disappear
on rejection and need only the revised reference. This uses default roles rather than matching
display names, so unrelated custom styles named `Normal` remain separate. Synthetic regression
tests cover both explicit and implicit references, inheritance, overrides, structural edits,
accepted/rejected text, native property revisions, and Office 2019 schema validation.

### A new heading borrowing a body paragraph's leading phrase

An anchored replacement region can contain both a new heading and a close edit of the original
body paragraph. Counting shared content words alone can tie those two candidates, even though
one is a much closer correspondence. A fully synthetic example is:

```text
Original body: Bronze radar channel cabinet enabled.
New heading:  Bronze radar channel cabinet service calendar for the coastal crew.
Revised body: Bronze radar channel cabinet disabled.
```

The heading has a paragraph style with `w:keepNext`, `w:outlineLvl w:val="1"`, and a 14pt run
size. Both candidates share the four leading content words with the original body. The heading
adds several unmatched concepts, while the revised body changes one word.

| Alignment | Word | LibreOffice | Docxodus before #1052 | Docxodus after #1052 |
|---|---|---|---|---|
| Original body counterpart | Not measured | Not measured | New heading | Revised body |
| New heading classification | Not measured | Not measured | Modified body | Inserted paragraph |
| Accepted/rejected paragraph text | Not measured | Not measured | Correct | Correct |

`IrBlockAligner.SameSlotPair` retains its positional preference when evidence is equal. A still-free,
non-crossing candidate can now outbid a same-slot pairing when it shares the same content-word
count but has strictly stronger content-word Jaccard overlap. With target and shared count fixed,
this means fewer unmatched distinct content words. The rare-word index probes one additional word
for a tie and considers only shorter candidate vocabularies. Genuine heading edits and paragraph
style changes can still pair; style names and font sizes are not a blanket matching prohibition.
Tests cover styled and unstyled insertions, genuine heading edits, body edits, paragraph boundaries,
splits/merges, unrelated rewrites, native inserted paragraph marks, both endpoints, schema validity,
and agreement between the indexed tie decision and exhaustive search.

### Document-default changes with table consumers

**Status:** Fixed (issue #1051, October 2026)

A literal `w:docDefaults` font/spacing change with otherwise identical style definitions used to
be lost whenever either input contained a table. The paragraph-only style projection deliberately
excluded tables: putting defaults into paragraph styles would raise their precedence above conditional
table formatting. Removing that gate alone would produce the wrong appearance.

Minimal synthetic input (same `Normal` definition and newly invented body/cell sentences on both sides):

```xml
<w:docDefaults>
  <w:rPrDefault><w:rPr><w:rFonts w:ascii="DejaVu Serif" w:hAnsi="DejaVu Serif"
    w:eastAsia="DejaVu Serif" w:cs="DejaVu Serif"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:rPrDefault>
  <w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="360" w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault>
</w:docDefaults>
```

The original declares DejaVu Sans, sizes 20, after 0, and line 240. Add an unchanged one-cell table
and the old accepted result retains those original values in both body and cell paragraphs.

| Consumer | Word | LibreOffice | Docxodus before | Docxodus after |
|---|---|---|---|---|
| Body and cell default font/spacing | Not measured | Not measured | Original defaults survive acceptance | Acceptance uses revised defaults; rejection restores original |
| Conditional first-row after/font override | Not measured | Not measured | Unchanged, but other inherited axes remain old | Override remains authoritative; other axes follow revised defaults |

`IrDocDefaultsConsumerProjection` resolves detached right sources with both defaults sets through
`FormattingAssembler`, materializes only affected literal font/size/spacing axes, and carries the old
direct properties in native `pPrChange`/`rPrChange`. The package keeps left defaults and style definitions.
The projection includes paragraph marks, including empty paragraphs. Inserted marks omit formatting
history so rejecting it cannot erase their structural insertion marker. Source slices receive unique
native revision IDs after emission; cached IR snapshots retain their original sources.

Synthetic tests cover conditional and direct precedence, inherited styles, edited text, inserted/deleted
paragraphs, row insertion, splits/merges, removed declarations, snapshot reuse, and Office 2019 validation.
The existing paragraph-only control remains green. Other package presentation changes and the original
unsupported consumer gates keep their existing behavior.

### Shared table-style cell margins in comparisons

**Status:** Fixed (issue #1053, October 2026)

The comparison style updater tracks paragraph/run properties, but table-style geometry has no native
style-level property history. A shared table style's `w:tblCellMar` therefore remained at its original
values even after accepting all revisions. The equivalent direct-table change already worked.

Minimal synthetic style payload (all body/cell wording is newly invented):

```xml
<w:style w:type="table" w:styleId="BeaconGrid">
  <w:name w:val="Beacon Grid"/>
  <w:tblPr><w:tblCellMar>
    <w:top w:w="300" w:type="dxa"/><w:left w:w="120" w:type="dxa"/>
    <w:bottom w:w="180" w:type="dxa"/><w:right w:w="120" w:type="dxa"/>
  </w:tblCellMar></w:tblPr>
</w:style>
```

The original uses top/bottom 0. Both packages reference the same style on an unchanged one-cell table.

| Change | Word | LibreOffice | Docxodus before | Docxodus after |
|---|---|---|---|---|
| Shared style top/bottom 0/0 → 300/180 | Not measured | Not measured | Acceptance retains 0/0 | Acceptance 300/180; rejection 0/0 |
| Direct table-margin control | Not measured | Not measured | Reversible | Reversible |
| Conditional first-row top 75 → 95, direct bottom 65 | Not measured | Not measured | Conditional style change lost | Acceptance 95/65; rejection 75/65 |

`IrTableStyleMarginProjection` keeps left table-style definitions and resolves right consumers under
both the retained and revised style graphs. It expresses table defaults through native `tblPrChange`
and changed cell/conditional exceptions through native `tcPrChange`, preserving each original direct
shell for rejection. Imported children still need projection when their parent is a retained shared
style. Unchanged same-URI header stories receive projected consumers when their original and carried
XML match; edited stories keep the existing relationship-aware emitter.

`FormattingAssembler` now merges margin axes independently, as required when a side is omitted from
a higher-precedence layer. See [the SDK's ISO/IEC remarks for top margins](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.topmargin?view=openxml-3.0.1).
`WordprocessingMLUtil` orders the merged margin children as well as the table/cell shells, so a direct
bottom margin followed by a newly projected top margin remains valid OOXML.

Synthetic regressions cover direct table/cell overrides, inherited and imported child styles,
conditional regions and changes, unrelated tables, edited/nested/inserted tables, row insertion,
removed declarations, logical margin axes, unchanged headers, combined document-default changes,
accept/reject text and geometry, and Office 2019 validation. The implementation reuses the detached
consumer sources introduced by the document-default fix rather than changing cached IR facts.

### One style id used for styles of different types in a comparison (issue #1184)

A `w:styleId` names one style across every type: two `w:style` elements may not share an id even when
one is a paragraph style and the other a character style (the Open XML validator reports
`Sem_UniqueAttributeValue` on `/word/styles.xml`). Two documents can still each use the same id for
styles of different types:

```xml
<!-- original -->
<w:style w:type="paragraph" w:customStyle="1" w:styleId="DocID"><w:name w:val="DocID"/>
  <w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="16"/></w:rPr></w:style>
<!-- revised -->
<w:style w:type="character" w:customStyle="1" w:styleId="DocID"><w:name w:val="DocID"/>
  <w:rPr><w:b w:val="0"/><w:sz w:val="16"/></w:rPr></w:style>
```

The [three comparison outputs supplied for #1187](https://github.com/JSv4/Docxodus/issues/1187#issuecomment-6415309420)
were produced with default options in Word for Mac, reported as approximately Word 2016. Their metadata
says `Microsoft Macintosh Word`, `AppVersion=15.0000`; the exact build and Formatting option were not
recorded. These observations describe those files, rather than every Word version or comparison setting.

| Revised document's `DocID` | Word's compare | Docxodus before #1185 | Docxodus after #1185 |
|---|---|---|---|
| Nothing in the revised document uses it | Original's paragraph style only in the #1184 real pair; **revised character style only** in the #1187 Mac control | Both styles under `DocID`: invalid package | Original's style only |
| An inserted run uses it (`w:rStyle="DocID"`) | Revised character style only, with `styleId=DocID`, `name=DocID`; inserted run still names `DocID` | Both styles under `DocID`: invalid package | Original's paragraph style keeps `DocID`; revised character style is copied as `DocID1` and the run names `DocID1` |
| An inserted paragraph uses it; the original's `DocID` is a character style | Revised paragraph style only, with `styleId=DocID`, `name=DocID`; inserted paragraph still names `DocID` | Both styles under `DocID`: invalid package | Original's character style keeps `DocID`; revised paragraph style is copied as `DocID1` and the paragraph names `DocID1` |

LibreOffice's own document comparison was not tried for these pairs.

**Analysis.** Docxodus keeps the original's styles part and copies in the revised styles it
lacks. The copy matched a revised style to an original one by type *and* id, so a revised character style
found no match and was copied in beside the paragraph style under the same id. Keying on the id alone
fixes the validity, but both source styles can still be needed. Dropping the revised style would point
the inserted run at a paragraph style, which a character reference cannot use, so the formatting would
be lost. Docxodus copies it under the first free id
`DocID1`, `DocID2`, …, and rewrites the references that mean it. Which style a reference means is read
off the reference: `w:rStyle` names a character style, `w:pStyle` a paragraph style, `w:tblStyle` a table
style, `w:numStyleLink`/`w:styleLink` a numbering style, `w:basedOn`/`w:next` a style of their own style's
type, and `w:link` the paragraph/character partner. A `w:style` without `w:type` is a paragraph style, and
the matching treats it as one.

A reference of the revised type to the colliding id cannot validly mean the original's style, but the
original can still hold one: a run whose `w:rStyle` names the original's paragraph style is invalid, yet
occurs. So the rewrite skips content only the original holds, where rejecting must give back the
original's reference unchanged: anything inside `w:del` or `w:moveFrom`, the archived old properties
inside `w:rPrChange`/`w:pPrChange`/…, the properties of a paragraph whose mark is deleted, and the
properties of a table whose every row is deleted. In the styles part and the numbering part only the
definitions copied from the revised document are rewritten. Content both documents share does follow the
revised style, which is what the revised document meant by it: an unchanged run is written from the
revised side, and a header or footer story the revision leaves unchanged is carried over from the
original but reads the same in both documents, so its references are rewritten as well. The copied style keeps its `w:name`, so the package carries two
styles with the display name `DocID`; the validator accepts that. Retaining both source names is
intentional; the style ids distinguish their references.

"Uses" counts only what enters the output: the stories that carry the revised content (body, headers,
footers, footnotes, endnotes, comments), outside original-only content; the revised styles that are
copied in (a `w:basedOn` or `w:link` from a revised style the output replaces with the original's does
not count); and the revised numbering definitions those stories or copied styles reach through
`w:numId` (`w:lvl/w:pStyle`). In a consolidation the output's body already holds every reviewer's
changes when a reviewer's styles are copied, so a reference there cannot say which reviewer it came
from; each reviewer's own package decides whether its style is used. That reviewer's numbering and
comment definitions are merged after its styles, and the rewrite is applied to them as they arrive. When
two reviewers both use a colliding style, the first reviewer's copy serves both, as for a same-type id.

**Code.** `Internal/StyleIdCollisions.cs` (collision test, use test, fresh ids, and the reference
rewrite `StyleIdRemap`), called from `IrMarkupRenderer.TrackStyleDefinitionChanges` (two-way compare) and
`PackageMerge.CopyMissingStylesFromOneDocToAnother` (consolidate). Tests: `DocxDiffCrossTypeStyleIdTests`.

**Decision for #1187.** The supplied Mac results neither rename nor merge the styles: they discard the
original style and retain the revised style's id and display name unchanged, even in the unused control.
In the referenced pair the original 8pt paragraph style is gone; in the reverse pair the original
bold/red character style is gone. Neither output archives the removed reference in a `w:pPrChange` or
`w:rPrChange`, so rejecting cannot restore that original formatting. The earlier #1184 observation is
therefore specific to its real document pair, not a universal rule about Word.

Docxodus deliberately keeps its existing policy rather than reproducing this formatting loss. Both
referenced styles survive under distinct ids, and formatting changes remain reversible. The two
referenced fixture shapes are checked through `DocxCompare.Compare`: accept and reject must match each
source's text, bold, colour and size after resolving style inheritance, with unique ids and no new
validation errors. No comparison implementation change was needed.

### Plain text inside a move-destination range (issue #1340)

A run between `w:moveToRangeStart` and `w:moveToRangeEnd`, outside any `w:moveTo`, is ordinary content. Word for the web preserves it when rejecting the move:

```xml
<w:moveToRangeStart w:id="3" w:name="move1" w:author="Alex" w:date="2026-05-01T09:00:00Z"/>
<w:moveTo w:id="4" w:author="Alex" w:date="2026-05-01T09:00:00Z"><w:r><w:t>amount</w:t></w:r></w:moveTo>
<w:r><w:t>XY</w:t></w:r>
<w:moveToRangeEnd w:id="3"/>
```

| Reader | Reject all |
|---|---|
| Word for the web, captured 2026-10-24 | keeps `XY`; removes only the moved destination text |
| LibreOffice | not adjudicated for these exact source inputs |
| `RevisionProcessor.RejectRevisions` before #1340 | drops `XY` |
| `RevisionProcessor.RejectRevisions` after #1340 | keeps `XY` |
| `DocxSession.RejectAllRevisions` | keeps `XY` |

Word also accepts and rejects two disjoint destination ranges with the same `w:name`, including a
range spanning paragraphs. The session now lists them as one supported move and resolves all its
ranges together. Each range still needs its own paired `w:id` and ordered, disjoint source and
destination content. Since issue #1385, author/date disagreement across one name's carriers refuses
resolving that move by id (it may join two reviewers' moves) but not accept-all or reject-all. Reused
IDs, overlapping same-named ranges and crossed ranges remain refused. A named range links explicitly marked moved content; its position
alone does not make ordinary content part of the move (ECMA-376 §17.13.5.24 and §17.13.5.28).

The processor inspects live content before removing moved wrappers. Range cleanup preserves
untracked runs and non-run content, including bookmarks, fields and originally empty content controls,
with their containers and properties. Controls emptied by the move and comment ranges whose moved
reference disappears do not preserve a second copy. Later passes still resolve deleted paragraph marks
and deleted content controls. This applies to
accepting source ranges and rejecting destination ranges.

`MoveRangeWordOracleTests` pins six original literal-OOXML source documents in
`TestFiles/RP/MoveRangeMembership/`: an unsplit control, plain text after and between moved wrappers,
a split destination, plain text outside the range, and a cross-paragraph split. Their manifest records
source hashes and native Word accept/reject DOCX, document XML and PDF hashes. All source packages
validate with Open XML SDK 3.5.1 (`Microsoft365`). The 36 endpoint checks exercise the stateless
processor, session bulk resolution and selective resolution against Word's actual paragraph lists;
all resulting packages must validate and contain no move markers. Native Word output is retained
unchanged in the evidence pack; some Word downloads contain unrelated settings-order findings, so
those outputs are evidence rather than validator-clean fixture inputs. Word exposed no build number.

Editing strictly inside a `w:moveTo` remains refused by `ReplaceTextAtSpan` and `SplitParagraph`:
coordinating changes to both moved sides is a separate editing operation. Text inserted at a same-
paragraph move edge still goes past its range marker. Existing ordinary content inside a range,
including text at an edge in another paragraph, now survives resolution by both APIs.

---

## Revisions: what makes accept-all unsafe, and what does not (issue #1385)

Real documents carry revision markup the selective resolver once refused wholesale. Each shape below
was checked against `RevisionProcessor`, LibreOffice 25.8 (load, Accept All / Reject All through UNO,
save as DOCX) and, where the producer was Word, against Word's own saved files.

### `w16du:dateUtc` on a move's content but not on its ranges

```xml
<w:moveFromRangeStart w:id="7" w:author="Reviewer A" w:date="2026-03-02T10:00:00Z" w:name="move1"/>
<w:moveFrom w:id="8" w:author="Reviewer A" w:date="2026-03-02T10:00:00Z"
            w16du:dateUtc="2026-03-02T09:00:00Z">…</w:moveFrom>
```

Files reported to be saved by Word (third-party test files written by following Word instructions)
have this shape: `CT_MoveBookmark` range starts carry
`w:author`/`w:date` only. Docxodus compared `dateUtc` across all of a move's carriers and refused the
move as `incoherent_move_metadata`. It now compares only the values present. A genuine author/date
disagreement still refuses resolving the move by id, since one name may then join two reviewers'
moves, but no longer blocks accept-all or reject-all.

| Reader | Word move with `dateUtc` on content only |
|---|---|
| Word (files reported to be its output) | writes it |
| LibreOffice | accepts and rejects it |
| `RevisionProcessor` | accepts and rejects it |
| `DocxSession` before #1385 | `Ambiguous`, `incoherent_move_metadata`; bulk refused |
| `DocxSession` after | one `Supported` move, no diagnostic |

The same holds for a missing `w:author` and an unparseable `w:date` (LibreOffice writes dates such as
`0-00-00T00:00:00Z`): LibreOffice and `RevisionProcessor` resolve them, and so does the session now,
listing the defect as an advisory diagnostic. Code: `RevisionOps.MetadataDiagnostic`.

### A move with one side missing is an insertion or a deletion

```xml
<!-- destination: no move range -->
<w:p><w:pPr><w:rPr><w:moveTo w:id="5" …/></w:rPr></w:pPr>
  <w:moveTo w:id="6" …><w:r><w:t>Clause four moves up.</w:t></w:r></w:moveTo></w:p>
<!-- source: a named range whose name has no destination -->
<w:p><w:pPr><w:rPr><w:moveFrom w:id="7" …/></w:rPr></w:pPr>
  <w:moveFromRangeStart w:id="8" w:name="m1" …/>
  <w:moveFrom w:id="9" …><w:r><w:delText>Clause four moves up.</w:delText></w:r></w:moveFrom></w:p>
<w:moveFromRangeEnd w:id="8"/>
```

Files reported to be Word's resave of this input (third-party test files) show Word rewriting the
destination as `w:ins` (content and paragraph mark) and the source as `w:del`, keeping the source's
now empty `w:moveFromRangeStart`/`End` pair around the `w:del`. Companion files reported to be Word's
output after resolving one other revision still contain that pair. There is no Word evidence for the
pair after its enclosed deletion resolves; both other oracles leave none after accept-all/reject-all. The mirror
shape (a ranged destination whose source has no range) and a destination with no source at all
convert the same way. LibreOffice and `RevisionProcessor` produce the same text for accept and
reject.

| Reader | Accept all | Reject all |
|---|---|---|
| Word (files reported to be its resave) | — converts the move to `w:ins` + `w:del`, keeps the empty range pair | — |
| LibreOffice | moved text at the destination only | moved text at the source only |
| `RevisionProcessor` | same text as LibreOffice, no markers left | same |
| `DocxSession` before #1385 | refused (`ambiguous_move_range_id`, or `unsupported_revision_family` on the empty pair) | refused |
| `DocxSession` after | same text, no markers left | same |

Code: `RevisionOps.BuildGroups` decides a move only once both named sides are known, per story part
(a source in a header and a destination in the body are a plain deletion and insertion); the inert
range pair is its own entry (`inert_move_range`).

### Property changes with no stored shell, empty wrapper ranges, interleaved move ranges

```xml
<w:pPr><w:pStyle w:val="Heading1"/><w:spacing w:before="240"/>
  <w:pPrChange w:id="0" w:author="Reviewer A" w:date="2026-03-02T10:00:00Z"/></w:pPr>

<w:customXmlDelRangeStart w:id="3" w:author="Reviewer A"/><w:customXmlDelRangeEnd w:id="3"/>

<w:p>…<w:moveToRangeStart w:id="2" w:name="m1" …/><w:moveTo w:id="3" …>…</w:moveTo></w:p>
<w:p><w:moveFromRangeStart w:id="5" w:name="m1" …/><w:moveToRangeEnd w:id="2"/>
  <w:moveFrom w:id="6" …>…</w:moveFrom><w:moveFromRangeEnd w:id="5"/>…</w:p>
```

| Shape | LibreOffice 25.8 | `RevisionProcessor` | `DocxSession` before #1385 | after |
|---|---|---|---|---|
| `w:pPrChange` with no `w:pPr` (schema-required; LibreOffice writes it) | reject clears the paragraph's properties | same | `malformed_properties_change` | reject clears, accept keeps |
| empty `w:customXml…Range` pairs | not even listed as changes | removes them | `malformed_range_topology` | `empty_wrapper_range`; resolution removes them |
| destination range ending just after the source range starts, no content in both | ignores the move (resolves only the nested deletions) | resolves the move | `overlapping_move_topology` | resolves the move, same text as `RevisionProcessor` |

For a paragraph or run change, an absent stored shell can only mean the empty set an explicit
`<w:pPr/>` or `<w:rPr/>` spells, which the session already accepted. Table and section changes stay
refused without their shell: an empty baseline would un-merge cells or drop the grid, a header-row
flag or the page size on reject, and `RevisionProcessor` removes an empty `w:tblGrid` outright, so
the two resolvers would disagree. Ranges of the two sides of a move matter only for which side the content between
them belongs to; the session resolves moved content by its own `w:moveFrom`/`w:moveTo` element, so
markers interleaving with no content between them have one reading.

### Cell insertions and deletions: who takes the grid columns (issues #1404, #1688)

```xml
<w:tr><w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/><w:cellDel w:id="1" …/></w:tcPr>…</w:tc>
      <w:tc>…</w:tc><w:tc>…</w:tc></w:tr>
<w:tr><w:sdt><w:sdtPr>…</w:sdtPr><w:sdtContent>
        <w:tc><w:tcPr><w:cellIns w:id="2" …/></w:tcPr>…</w:tc></w:sdtContent></w:sdt>…</w:tr>
```

Measured in desktop Word 2024 (16.0.20326) with Accept All and Reject All on authored documents: a
three- or four-column table of 2400-twip columns, one revised row above an unrevised one unless
noted. No file drew a repair prompt. Cells are written `text×span`; `-` is `w:cellDel`, `+` is
`w:cellIns`. The cell leaves on accepting a deletion and on rejecting an insertion; Word resolves
the two the same way, so one column serves both.

| Row | Word, when the marked cells leave | Docxodus (session and `RevisionProcessor`) |
| --- | --- | --- |
| `A ±B C` | `A×2 C`, `tcW` 4800 | same |
| `A B ±C` | `A B×2` | same |
| `±A B C` | `B×2 C` | same |
| `±A ±B C` | `C×3` | same |
| `±A B ±C` | `B×3` | same |
| `±A B×2 D` | `B×3 D` | same |
| `gridBefore=1`, `-B C D` | `C×2 D`, `gridBefore` kept | same |
| each cell in its own `w:sdt`, `A ±B C` | `A×2 C`; `B`'s `w:sdt` is gone | same |
| each cell in its own `w:sdt`, `±A B C` | `B×2 C`; `A`'s `w:sdt` is gone | same |
| `A`, then one `w:sdt` around `-B C` | `A×2 C`; Word drops that `w:sdt` in both directions | `A×2 C`; the `w:sdt` stays around `C` |
| `±A ±B ±C`, one reviewer or two | the row is removed | same |
| the same in each cell's own `w:sdt` | the row is removed | same |
| a table whose only row is `±A ±B ±C` | the table is removed; the paragraphs around it stay | same |
| that table as a cell's only content before its closing paragraph | the table is removed; the cell keeps the paragraph | same |
| `-A B C` in every row (a whole deleted column) | every row `B×2 C`; saved as a `4800 2400` grid without spans | every row `B×2 C` on the three-column grid; Word lays it out at the same widths |
| `+A B C` in every row (a whole inserted column) | every row `B×2 C`; saved the same way | every row `B C`: nothing is widened |
| a table of one row, `A -B C` | `A×2 C` | same |
| a table of one row, `A +B C` | `A×2 C` | `A C`: nothing is widened |
| `A +B C` with a `w:tblGridChange` recording a two-column grid (inconsistent: the other row has three cells) | `A×2 C` on the three-column grid; the recorded grid is ignored | `A×2 C`; the recorded grid is restored |

Word's rule has no condition in it: a cell that leaves always gives its grid columns to the nearest
staying cell before it, cells that start a row give theirs to the first staying cell after them, and
the widened cell's `w:tcW` becomes the width of the grid columns it then spans (`2400` to `4800`
above; `9016` over a `5296 1860 1860` grid in the Word-authored `RP034-Deleted-Cells.docx`, where the
cell already stated `9016` and summing cell widths would give `15027`). A content control around the
leaving cell alone goes with it. A row with no cell left is removed, and a table with no row left.
Word Online resolves none of these marks.

Word 2024 does not write these marks itself. With Track Changes on, inserting or deleting a column,
inserting or deleting cells, and merging cells are all carried out untracked; only table, grid and
cell *property* changes are recorded (and deleting a row marks the row). So the marks reach Docxodus
from other producers, from older Word files, and from Docxodus itself (`InsertTableColumn` while
recording, and `DocxDiff`), and Word's unconditional merge does not undo two of those:

| Input | Word, Reject All / Accept All | Docxodus |
| --- | --- | --- |
| a tracked `InsertTableColumn` on a 3×2 table of 2400-twip columns | Reject: three cells per row, the first twice as wide as the others (`3600 1800 1800`) | Reject: the original table |
| a `DocxDiff` redline of a table that lost its first column | Accept: the revised table (Word does not merge here, see below) | Accept: the revised table |
| `RP035-Inserted-Cells.docx` (older Word: one cell split into three, with the old span recorded) | Reject: one cell spanning four columns, wider than the table | Reject: one cell spanning three |

Docxodus therefore asks one question before widening, in `TableGridModel.RemoveCells`: once its
cells have left, is the row narrower than its table? If so the row is made whole by Word's rule. If
not, nothing is widened: the property changes resolved with the mark (a restored grid, a restored
span) already describe the row, whoever wrote it. How wide the table is depends on what the stated
grid describes:

- The grid describes the table *without* its deleted cells. A row that loses a deleted cell must
  still fill it, so accepted deletions are measured against the stated grid. A comparison that
  removed a column narrows the grid, the cells that stay fill it, and nothing is widened.
- The grid describes the table *with* its inserted cells, so it says nothing about a row without
  them, and a recorded old grid can fit no row (`RP035` records five columns for a three-column
  table). Rejected insertions are measured against the rows that keep every cell and were there
  before: an inserted row has the new table's columns, so in a comparison that added a column and a
  row it would stretch a cell of every other row. When no such row is left
  (a whole inserted column, a different inserted cell in every row, a table of one row) nothing is
  widened. That is also what makes rejection reversible for a comparison that inserted a cell into
  a row already short of the grid: the original row comes back (the redline reversibility proof
  checks it).

The session resolves a revision's property changes before its cells, and `RevisionProcessor`
restores properties before it removes rejected insertions, so both measure the restored row.

One condition does sit in Word's rule (issue #1694). When the deleted cell's own last paragraph
mark is tracked as deleted (as `DocxDiff` writes a removed cell, content and mark struck), Word's
Accept All removes the cell without widening anything and leaves the row short:

| Row, deleted cell's content | Word Accept All | Docxodus |
| --- | --- | --- |
| `A -B C`, `B` plain, or only its run deleted, or empty | `A×2 C` | same |
| `A -B C`, `B`'s run and paragraph mark deleted, or `B` empty with its mark deleted | `A C` | same (before #1694: `A×2 C`) |
| `-A B C` or `A B -C`, the same | `B C`, `A B` | same (before #1694: `B×2 C`, `A B×2`) |
| a `DocxDiff` redline of `A B C` / `D E F` against `B C` / `D E F` | `B C` / `D E F`, the revised table | same (before #1694: `B C×2` / `D E F`) |

The same paragraph-mark state on an inserted cell changes nothing: Word's Reject All widens the
neighbour whether or not the inserted cell's content and mark are tracked.

`TableGridModel.RemoveCells` reads the mark from the leaving cell: such a cell hands on no columns.
The cell therefore has to leave while its paragraph mark is still tracked. The session already
resolves a revision's cells before its paragraph marks; `RevisionProcessor` now removes deleted
cells at the start of accepting rather than at the end, which it can do because accepting changes
none of the properties (spans, grid) a deletion is measured by. A session caller who accepts the
paragraph-mark deletion by itself first and the cell deletion afterwards gets the widened row: the
mark is no longer tracked when the cell leaves. Word has no measured equivalent of that order.

Remaining differences, all in the tables above: Docxodus undoes its own and older Word's recorded
insertions where Word merges cells; a rejected insertion is not widened when no row keeps every
cell (a whole inserted column, a table of one row), where Word merges; and a content control around two
cells stays around the cell that stays. The session measures a rejected insertion against
the rows one revision leaves untouched, `RevisionProcessor` against the rows no mark touches; they
give the same table for every row above.

---

## Strict conformance: the same markup under different namespace URIs (issue #1268)

ISO/IEC 29500 Strict packages, which Word writes as "Strict Open XML Document", spell every
WordprocessingML name and relationship type in the `http://purl.oclc.org/ooxml/` family instead of
the transitional `http://schemas.openxmlformats.org/` one. For this reproducer the markup is otherwise
identical:

```xml
<w:document xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"><w:body><w:p>
  <w:del w:id="31" w:author="Review Example"><w:r><w:delText>Amber prism</w:delText></w:r></w:del>
  <w:ins w:id="32" w:author="Review Example"><w:r><w:t>Indigo prism</w:t></w:r></w:ins>
</w:p></w:body></w:document>
```

with `_rels/.rels` naming the main part through
`http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument`.

| Consumer | Strict input |
|---|---|
| Open XML SDK 3.5.1 validator (Office 2021) | 0 findings, as for the transitional twin |
| LibreOffice | renders the revisions as it does for the transitional twin |
| Word | converts Strict to transitional on open (not re-run for this reproducer) |
| Docxodus before #1268 | `DocxDiff`/`DocxCompare` and `HtmlConversionOps` converted; every other entry point matched transitional `W.*` names against Strict XML and found nothing — accept/reject left the markup, `HasTrackedRevisions` was `false`, `WmlToHtmlConverter.ConvertToHtml(WmlDocument)` threw because it found no `w:document` |
| Docxodus after | identical results to the transitional twin |

**Why.** The XDocument pipelines compare element names, and an element in a different namespace is a
different name. The Open XML SDK converts the namespaces when the package is written back, which is why accept/reject
returned a transitional package that still held the unresolved `w:ins`/`w:del`: the translation came
after the revision transforms had already skipped them.

**Code.** `StrictOoxmlNormalizer` rewrites the URIs. Code that opens a `WmlDocument` to read or change
its content takes the bytes from `DocxodusDocument.GetTransitionalBytes()`: the
`OpenXmlMemoryStreamDocument` constructor, `DocumentBuilder` (which converts each Strict source once on
entry), `DocumentStructureAnalyzer`, `MetricsGetter`, `OpenContractExporter`, `WmlDocument.MainDocumentPart`
and the rest. Code that reports on the package itself (hashes, manifests, deliverable verification)
keeps reading `DocumentByteArray`. `DocxSession` opens its live package from the conversion, keeps the
caller's exact bytes as the opening package (delivery source, verification baseline). `SemanticDiff`
runs its bounded package inspection on the bytes as given, then compares a Strict side's conversion,
so the semantic changes and delivery receipt of a session opened on Strict bytes show only its edits.
The Strict test reads only the main part's root start tag, so a transitional package costs one small
read. A damaged zip entry is copied through unconverted, and a package the conversion cannot read at
all is opened as it is, so damage fails where and how it did before the conversion existed. The `WordprocessingDocument` overloads receive a package the
caller already opened and are not converted. Tests: `StrictOoxmlRevisionTests`.

**Known limitation: value spaces.** `StrictOoxmlNormalizer` rewrites namespace and relationship URIs
only. Strict also narrows some value spaces, and those values pass through unchanged: `w:jc` is
`start`/`end` rather than `left`/`right`, `w:ind` uses `w:start`/`w:end`, and percentage widths are
written as `"50%"`. Docxodus already reads the `w:ind` and percent-suffixed spellings (see the sections
on each), but `WmlToHtmlConverter.CreateStyleFromJc` maps only `left`, `right`, `center` and `both`,
so a Strict `start`/`end` paragraph alignment is not rendered.


## Literal tabs inside text nodes (#1353)

The issue's Word example treats `<w:t xml:space="preserve">&#9;</w:t>` like `<w:tab/>`:
its position is the paragraph's next declared stop. A common docx-js shape has an empty run,
a tab-only text run, then a header label. The converter previously emitted the literal character
as browser whitespace, so a right-aligned label stayed near the left margin.

The converter now expands literal tabs in live and deleted text before the normal formatting
and tab-width pipeline. Body text, headers and footers use the same path. Each text fragment
keeps its attributes, formatting and revision owner; leading, consecutive and trailing tabs stay
in order. Field instructions retain literal tab whitespace and do not acquire layout tabs.
Native regressions compare complete visible text and tab markup with explicit-tab controls;
worker/pagination and export regressions check the physical right edge and PDF text/drawing facts.
Browser verification also found explicit tabs inside visible deletion wrappers using a full-width
spacer without accounting for the deleted text. The label wrapped back to the left margin. Revision
content now reuses the shared browser-aligned tab renderer, measuring visible deleted text and
skipping hidden deletion/move-source content. Guards keep field boundaries and revision ownership.
This implements the reported equivalence; no new Word capture is claimed.

## Floating shape clearance and stacking (#1346)

A 144 × 72pt `wps:wsp` rectangle, or the same rectangle inside `wpg:wgp`, can be
placed between two paragraphs with `wp:anchor`, column-relative horizontal offset 0,
paragraph-relative vertical offset 0, and `wp:wrapTopAndBottom`. The drawing is outside
its paragraph's text line. Dropping its SVG also drops its wrapping exclusion; treating
it as an inline SVG makes `wrapNone` consume height. The complete valid packages are
constructed by [the floating-shape fixture](../npm/tests/docx-floating-shape-fixture.ts).

The converter now separates SVG ink from text clearance. Top/bottom drawings reserve
the union of their bottom edges in the anchor paragraph. The paginator places the ink
and assigns drawing layers on the physical page. An explicit page stacking context is
necessary in standalone export: its cleanup removes `contain` and `will-change`, and
without another context a negative `z-index` drawing paints below the opaque paper.
The export regressions inspect PDF drawing/text operators as well as HTML geometry.

The local comparison used LibreOffice 25.8.7.3 and source-bound Chromium PDF exports.
Office Online was unavailable; these observations do not establish Word parity.

| Input | Word | LibreOffice | Docxodus |
| --- | --- | --- | --- |
| Paragraph-relative rectangle/group, top/bottom wrapping | Not captured | Keeps ink and clearance | Keeps ink and clearance |
| `behindDoc="1"`, no wrapping, with body text | Not captured | Ink behind text | Ink behind text and above paper |
| Teal `relativeHeight="4294967295"` followed by orange `relativeHeight="2147483648"` | Not captured | Orange above teal | Teal above orange |
| Filled rectangle with a triangular tight/through wrap polygon | Not captured | Uses rectangular clearance | Uses the supplied contour |
| Floating hexagon / simple inline VML rectangle | Not captured | Draws the geometry | Draws the geometry |

The SDK exposes `relativeHeight` as an unsigned 32-bit value
([Microsoft API reference](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.wordprocessing.anchor.relativeheight?view=openxml-3.0.1)).
Docxodus maps numeric order to dense CSS ranks rather than clamping it to CSS's signed
range. The high-value ordering and contour differences above need a Word capture
before either renderer can be treated as a Word reference for those variants. The
benchmark records them rather than changing the source values to match LibreOffice.

Hexagon geometry follows the ECMA preset equations (`adj=25000`, `vf=115470` by default),
including the shorter source side and subsequent group transform. The definitions were checked
against [LibreOffice's published copy at 5044a9a](https://github.com/LibreOffice/core/blob/5044a9a5719bba9402184438e5d66586de01d20f/oox/source/drawingml/customshapes/presetShapeDefinitions.xml).
Triangle and five-point-star paths use the same published preset definitions, including apex,
inner-radius and horizontal/vertical factor adjustments. They are evaluated in the source frame
before group scaling. Unequal parent scaling with a rotated child remains an approximation and
now reports partial content in both geometry-only and textbox groups; strict export rejects it.
This is partial coverage of #1554: OMML, custom paths, other presets and EMF/WMF remain outside
the polygon change; plain inline VML lines are covered below. Native LibreOffice references and
independent formula evaluation support the new polygons; no new Word reference is claimed.

Simple VML rectangles follow the declared fill/stroke flags and colours. Their default outline is
one pixel ([Microsoft VML reference](https://learn.microsoft.com/en-us/windows/win32/vml/msdn-online-vml-strokeweight-attribute));
unitless stroke weights are EMUs. Drawing these primitives avoids injecting a placeholder label
into the PDF text inventory. Other geometry, unsupported formulas and positioned VML retain the
ordinary unsupported-content policy.


Plain inline VML lines use `from`/`to` as endpoint coordinates, normalize the bounding origin,
and preserve both directions. Unitless endpoint coordinates are CSS pixels outside groups;
physical `pt`, `px`, `in`, `cm`, `mm` and `pc` units are accepted. Office overrides the older
VML omitted `to` default with [50pt on each axis](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/c9213df2-ecc4-434f-8b6c-23d6db4f117c)
and specifies [9pt left/right wrap distances](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/72cca723-d706-4c31-9daf-d99448eeaa4d).
The default pen is 0.75pt. Width/height styles do not replace the endpoint span.

SDK-valid LibreOffice probes support normalized nonzero origins, horizontal/vertical spans,
and retained layout for hidden strokes. A line alone in a paragraph starts at its top;
with adjacent text it uses the inline baseline. The sole-object inventory excludes hidden
content and unselected compatibility branches but retains breaks, note references, authored
spaces and other media. It ignores only the converter's appended empty-paragraph placeholder.
The existing browser text-baseline correction and pixel quantization can separate mixed text
from line ink by up to 1.5pt in these probes; this change does not alter that shared correction.

No Word capture is claimed. LibreOffice drops reversed lines and uses a hairline for omitted
pen widths, so it is not an oracle for those two properties: endpoint direction follows the
source geometry and the default pen follows Office's specification. Explicit zero-width pens
and zero-length lines retain `Other` diagnostics because their native paint/layout differs
from a zero-width SVG stroke and an ordinary inline box. Grouped lines, multiple shapes in
one carrier, positioning styles and stroke effects also retain the existing unsupported policy.


## Tables: zero-width fixed cells keep a measurable sliver (issue #1201)

A fixed-layout table with `gridCol w:w="0"`, `tcW w:w="0" w:type="dxa"`, and zero
cell margins does not have an entirely invisible first cell in Word for the web. Native PDF
captures put the following cell about **1pt** after the body edge. With two zero grid columns
spanned by one cell, the borderless offset is still 1pt; two separate zero-width cells give
2pt. Explicit 12pt side padding remains additional to that content width. Default margins and
borders have further geometry differences; these observations do not resolve their general rules.

The converter gives this combination 1pt of content width and clips horizontal overflow.
It checks all grid columns the cell spans, its zero absolute preferred width, and fixed layout.
A missing grid width, a positive preferred width, and explicit autofit do not trigger the rule.
The shared cell-width calculation uses the same content width for tab placement. PageMap
registration retains measurable cell and paragraph fragments, including empty paragraphs;
there is no exception that forgives missing zero-width anchors.

The byte-exact native Word inputs, hashes, fonts, and capture geometry are recorded in
`TestFiles/ZeroWidthColumns/word-observations.json`. The original author fix is reused for
its grid-span lookup and horizontal clipping; the native captures correct its assumption
that the resulting column has exactly zero width. Tests: `ZeroWidthColumnTests` and
`npm/tests/zero-width-column.spec.ts`.

## Blocks taller than a page: exact rows, header rows, nested tables and border groups (#1202)

### Bordered footnotes must use the group fragmenter too (#1491)

An ordinary footnote paragraph containing seventy 16pt lines fits across two Letter pages.
Adding a paragraph border makes `CreateBorderDivs` wrap it in a `div`; previously both note
splitters recognized only paragraphs and tables, so they carried the entire wrapper and the
final export correctly rejected its clipped text. A hundred-line control additionally exposes
the later-continuation path after the first page has split successfully.

```xml
<w:footnote w:id="1">
  <w:p><w:pPr><w:widowControl w:val="0"/>
    <w:pBdr><w:bottom w:val="single" w:sz="8" w:space="2" w:color="2060A0"/></w:pBdr>
    <w:spacing w:before="0" w:after="0" w:line="320" w:lineRule="exact"/>
  </w:pPr><w:r><w:footnoteRef/></w:r>
  <w:r><w:t>Ash001 The archive entry is complete.</w:t><w:br/>
    <!-- repeat uniquely labeled lines through Ash070 -->
    <w:t>Ash070 The archive entry is complete.</w:t></w:r></w:p>
</w:footnote>
```

| Original Ash probe | LibreOffice 25.8.7.3 | Main before fix | Fixed Docxodus |
| --- | --- | --- | --- |
| 70 lines, box or bottom border | Two pages, all 70 labels | Clipping refusal | Two pages, all 70 labels |
| 70 lines, no border or separate paragraphs | Two pages, all 70 labels | Complete | Complete |
| Three lines, box border | One page, all three labels | Complete | Complete |

No fresh Word footnote capture is claimed. The shared group's existing open-border convention
comes from the registered body-border observations below: preserve side borders, omit the bottom
on a head and top on its continuation. `splitFootnoteToFit` and `splitContinuationForPage` now
both call `splitBorderGroup`, passing their exact payload measurement. Source paragraphs and
painted-border metadata survive the same Range split used in the body. The clipping guard is
unchanged; this does not make arbitrary oversized objects splittable.
Table-cell splitting calls the same group helper. The note's existing fresh-band policy controls
line-keep relaxation, and a heading that keeps with its successor remains with that successor's
first nonempty fragment instead of preventing every split of the group.

Placing the same 100-line paragraph in a single-cell footnote table exposes a separate native
reference limitation. With a leading note-marker paragraph and required trailing paragraph,
LibreOffice 25.8.7.3 retains only one of the 100 labels, with or without the border; fixed
Docxodus retains all 100 across three pages. The paired benchmark preserves both complete
source contracts but marks these two LibreOffice references ineligible and unscored pending
valid native references. The other eleven authored comparisons have complete references.

Native Word for the web exports of the exact inputs are recorded in
`TestFiles/OversizedPageBlocks/word-observations.json`. All twenty-three inputs have zero Open XML SDK
Microsoft365 findings. The browser regression checks compare the complete word multiset on every
page, including clipped words and duplicate occurrences, rather than only looking for selected markers.

Word places an oversized exact row alone on a new page and clips it at the paper edge. In the
300pt by 160pt twelve-line probes, Cedar01 through Cedar10 remain on page 2; Cedar11 and Cedar12 are
absent, and CedarAfter starts page 3. A footer overlaps the last visible row line. The same inventory
is observed when all twelve words are a single soft-wrapped text node. The standalone PDF writer
needs the existing whole-text clip expansion at this outer boundary too, or Skia drops the last
partly visible word. Text wholly outside the paper is made invisible without changing line boxes
or source anchors, so expanded clip bounds do not emit it on a later physical PDF page.

The paginator identifies the particular oversized exact row responsible for a box's overflow,
including its table-column boxes. Visible source anchors remain required. PageMap omits a wholly
clipped source only after checking its positive rectangle against the actual clipping edge. The
body's horizontal overflow remains visible; the page box clips at the paper. A real footnote band
keeps its protected body boundary.

A table's first fitting fragment participates in normal placement. This keeps OuterHead on page 1
in the nested-table case instead of moving the whole table. Word's oversized exact header cases,
including independent 200pt and 400pt controls, place the two body rows on page 3 and the following
paragraph on page 4. A conditional page break after those tables preserves that observation. A
400pt first row without the header flag keeps the following paragraph on page 3.

Bordered paragraphs and their shared-border groups split between their paragraph blocks. The
painted top/bottom sides are omitted at an internal continuation boundary, retaining the existing
physical border-width painter. Row spans and footnote-bearing table shapes retain their established
safety checks.

These observations establish page placement and visible text for the registered cases. They are
not a full Word raster score; native PDF bytes and font identities are retained with the captures.

A body ending in a table still has Word's required final paragraph, even if the package has no
serialized paragraph after the table. Its normal paragraph style determines whether it fits or
creates a blank final page. Native controls at 110pt and 130pt row heights, plus a 24pt default
line-height variant, distinguish this from a one-twip structural spacer. The converter inserts
this paragraph before formatting assembly as a view-only block with no source identity; explicit
final paragraphs remain unchanged. Tests retain every physical Word page, including blank ones,
and compare PDF crop boxes and exact per-page word inventories. Microsoft's
[blank-page guidance](https://support.microsoft.com/en-us/word/delete-a-page-in-word) describes
the required end paragraph and its ability to cause a blank last page.

### A merged cell taller than the page, inside another table

Word breaks a table between the rows that a vertically merged cell spans, also when the table sits in
a cell of another table. In the document below the inner table's first column is one merged cell
beside eighty rows.

```xml
<w:tc><w:p/>                                      <!-- the outer table's only cell -->
  <w:tbl>
    <w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>RowanSpan</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Rowan01</w:t></w:r></w:p></w:tc></w:tr>
    <w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>
          <w:tc><w:p><w:r><w:t>Rowan02</w:t></w:r></w:p></w:tc></w:tr>   <!-- … to Rowan80 -->
  </w:tbl><w:p/></w:tc>
```

| Document | LibreOffice 24.2 | Docxodus before | Docxodus after |
|---|---|---|---|
| eighty rows beside one merged cell, nested | 2 pages, Rowan01 to Rowan50 on the first | "Page 2 body content is clipped" | 2 pages, every row once |
| one column, first cell merged over two empty rows, then a last row | the empty rows take no height | "source anchor tr:… has no measurable fragment" | exports; the empty rows take no height |

No Word output was captured for these two documents. One rule (`recoverOversizedMergedGroups`) now
serves a table in the page body and a table in a cell: a group taller than the page is cut between its
rows, and its first rows start right under the content before it instead of on a new page. As before,
a group with a repeated header row or an exact-height
row stays whole. A block that still fits no page is exported and named in the render report; with
`unsupportedContent: "strict"` the export fails with `pagination_failure` instead (see "Readiness and
diagnostics" in `docs/architecture/standalone_paginated_export.md`). Tests:
`pagination-oversized-merge.spec.ts`, `export-incomplete-content.spec.ts`.

## External relationship targets `System.Uri` cannot parse (issue #1388)

A link to several recipients can arrive as one `mailto:` target with the addresses separated by `;`
(the reporter attributes the shape to Outlook; a LibreOffice regression document carries it too):

```xml
<Relationship Id="rId9" TargetMode="External"
  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
  Target="mailto:a@example.com;b@example.com"/>
```

`System.Uri` reads `mailto:` as `user@host` and rejects the host `example.com;b@example.com`
("Invalid URI: The hostname could not be parsed."). A `,` or space between addresses, or a trailing
`;`, fails the same way; a local part starting with `-` (`mailto:-a@example.com`) parses fine.
System.IO.Packaging parses every relationship target into a `Uri` when it first reads a part's
relationships, so it throws.

| Consumer | `mailto:a@example.com;b@example.com` |
|---|---|
| LibreOffice 25.8 (`--convert-to docx`) | opens; writes the target back unchanged |
| Open XML SDK 3.5.1, opened from a stream | opens; swaps the target for a random `rewritten://{guid}` and swaps it back only when that package is disposed |
| Docxodus before #1388 | `DocxCompare`, `Consolidate`, `RevisionProcessor.AcceptRevisions(WmlDocument)` and `WmlToHtmlConverter.ConvertToHtml(WmlDocument)` threw: `OpenXmlMemoryStreamDocument` reads the relationships through System.IO.Packaging before the SDK can swap them. `DocxSession.Save` worked but wrote `rewritten://{guid}`, because it takes its bytes before disposing the package; compare outputs did too once the throw was bypassed, because relationships copied between packages carry the swapped `Uri` |
| Docxodus after | the package outputs listed below keep the target as the input spelled it; `ListHyperlinks`, the markdown projection, run formatting, linked-image targets, the IR, semantic changes and HTML `href` values (once HTML-decoded) report it as spelled; `AddHyperlink`, `UpdateHyperlink` and markdown links accept it |

**Code.** `PackageOpenRepair.Repair`, called from `StrictOoxmlNormalizer.NormalizeForReading` (the
reading funnel behind `GetTransitionalBytes()`, `DocxSession` and the `HtmlConversionOps` byte entry
points), rewrites each non-empty external target that fails `Uri.TryCreate(...,
UriKind.RelativeOrAbsolute)` (the SDK's own test) to `x-docxodus-verbatim:` followed by the target,
percent-escaped (`PackageOpenRepair.EncodeTarget`). That is a valid URI, the same for the same
target in either compare input, and needs no state to undo (`DecodeTarget`). An empty target is left
alone, so System.IO.Packaging rejects it as it always has. **Reserved spellings.** A target that
already starts with the scheme is encoded too, unless the rest of it is a non-empty, canonical
percent-escaped string (exactly what `Uri.EscapeDataString` writes). Those targets, a whole class
such as `x-docxodus-verbatim:mailto%3Aa%40example.com`, are read as encodings and decoded on the way
out; every other spelling, `x-docxodus-verbatim:` alone included, survives. This keeps reading
idempotent: funnel output read through the funnel again is unchanged. **Where it is undone.** The
decode runs where a target leaves the package model: `ZipPackageOutputNormalizer.Normalize` for
package bytes (`DocxSession.Save` and its checkpoints, `OpenXmlMemoryStreamDocument`'s modified
documents, `BreakLinkToTemplate`, `DocumentBuilder.ExtractGlossaryDocument`), `TargetText` for
readers, and the semantic package detector. The decoded value is written as XML writes an attribute,
so a tab or line break in a target comes back as itself, and every relationships part the repair
rewrites is written as UTF-8, so the output side finds its encodings whatever the part declared.
Writers take a caller's target through `TargetUri` and refuse one holding a character XML cannot
carry. A checkpoint the session reopens (undo of a whole-package change, transaction rollback) is
read back through the funnel, and undo snapshots keep a relationship's `Uri.OriginalString`. Paths
that open caller bytes without the funnel are left on the SDK's own swap, which only `TargetText`'s
`Uri.ToString()` fallback covers. A package with no such target is read as the same array. Tests:
`UnparsedExternalTargetTests`.

## Packages with untyped, missing or generically typed parts, or duplicate relationship Ids (issue #1384)

Four package defects found in documents from converters and in LibreOffice's regression files:

```xml
<!-- (a) word/_rels/fontTable.xml.rels targets a font the zip holds, but [Content_Types].xml has
     no Default for "ttf" and no Override for the part -->
<Relationship Id="rIdEmb1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"
  Target="fonts/ExampleSans-regular.ttf"/>
<!-- (b) the same relationship with no zip entry at all -->
<!-- (c) a glossary document or custom XML properties part typed only by
     <Default Extension="xml" ContentType="application/xml"/> -->
<!-- (d) two relationships in one .rels part sharing an Id -->
<Relationship Id="rId5" Type=".../relationships/fontTable" Target="fontTable.xml"/>
<Relationship Id="rId5" Type=".../relationships/image" Target="media/image2.wmf"/>
```

| Consumer | (a) untyped part | (b) missing part | (c) generic XML type | (d) duplicate Id |
|---|---|---|---|---|
| LibreOffice 25.8 (`--convert-to pdf`) | opens | **refuses** ("source file could not be loaded") | opens | opens; see below |
| Open XML SDK 3.5.1 | System.IO.Packaging ignores a zip item with no content type, so the part does not exist; the first full part-graph load (a session `Save`) throws "Part ... doesn't exist in the package" | same | open throws "invalid part with an unexpected content type" | open throws `XmlException` "ID conflicts with the ID of an existing relationship" |
| Docxodus before #1384 | a session opened and projected but `Save` threw; compare dropped the relationship and with it the font | session `Save` threw; compare dropped the relationship | every front door threw at open, except that a session over custom XML properties threw only at save | every front door threw at open |
| Docxodus after | the part keeps its bytes and gains an Override, under its zip entry name, typed by the relationship (fonts, images and thumbnails by extension); a part nothing types is left, and the open fails as before | for an embedded font, an image or the package thumbnail the relationship and any Override for the part are dropped; for any other kind (header, footer, notes, comments, glossary, OLE, ...) the read step leaves it: a session fails as before, and the `WmlDocument` paths drop the relationship as before | the part gains an Override with the type the relationship requires | renumbered when at most one of the colliding relationships is referenced by Id; otherwise left, with every member also excluded from the other repairs, and the open fails as before |

The issue reports Word opening and saving (a); Word was not re-run for this entry, and neither was
Word's handling of (b), so the drop is Docxodus's choice, not a copy of Word's.

**Duplicate Ids.** OPC (ECMA-376 Part 2) requires each Id to be unique within its relationships part,
so the package is invalid and the spec names no winner. LibreOffice is not type-aware: given two
hyperlinks with one Id it links to the second, and given a header and a footer with one Id, which the
`w:headerReference` and `w:footerReference` both name, it shows the first relationship's story in both
places and loses the other. Given a styles relationship and a hyperlink with one Id, in either order, it
keeps both, because it reaches styles by type, not by Id. Docxodus repairs only the shape that has a
unique answer: among the colliding relationships at most one is of a kind referenced by Id, the rest
being single-instance kinds reached by type (`PackageOpenRepair.ReachedByType`: styles, theme, font
table, settings, numbering, notes, comments, glossary, custom XML, properties, thumbnail and the like).
That one keeps the Id and the others are renumbered `{id}_{n}`, so no part is lost and every reference
still reaches what it named. This is the wild-caught shape: a writer that numbered appended image
relationships from Ids the theme and font table already held. When two or more colliding relationships are referenced by Id, nothing says which reference meant
which, and the package is left for the open to reject. Every member of such a group is also excluded
from the absent-part and content-type repairs: dropping a header the zip lacks would hand the shared
Id, and so the header's reference, to the footer, which LibreOffice then shows in both places.

**Which relationships are repaired.** A relationship to a part the zip lacks is dropped only for an
embedded font, an image or the package thumbnail: the reference that remains (`w:embedRegular r:id`,
`r:embed`, none for the thumbnail) is harmless on every front door, and LibreOffice loads the saved
output. Whether a part is present is decided the way System.IO.Packaging decides it for ordinary
part names: the target is resolved with `PackUriHelper.ResolvePartUri` (dot segments, fragments,
queries, backslashes and surrounding spaces as the SDK treats them), and compared, without case,
with the part names the zip entries form under `PackUriHelper.CreatePartUri`, an interleaved part
stored as `name/[0].piece` ... `name/[n].last.piece` counting as `name`. A name more than one entry
forms (case variants of an entry, or an entry beside pieces of the same name) is ambiguous, because
which entry the packaging layer takes depends on their types and order, so the repair neither types
nor drops it. For entry names System.IO.Packaging never takes as parts (raw non-ASCII characters,
raw `{`, `}`, `^`, `|` or a backtick, escapes of unreserved characters such as `%41`) the repair sees the normalized
name as present; the open still fails on such a package, as on main. A target that does not resolve,
or resolves to something that is not a valid part name (`media/`, `.`), is never dropped. Only a
relationship whose `TargetMode` is absent or `Internal` (surrounding whitespace ignored, as
System.IO.Packaging ignores it) is treated as internal; `External` with whitespace is external, and
any other value is left for the open to reject. An Override is matched to an entry as the packaging
layer matches it: by the entry's own spelling, case included (the hex digits of an escaped non-ASCII
byte compare without case; an escaped ASCII character's do not), and an Override that names the
entry in another case is rewritten under its spelling rather than joined by a second; an added
Override names the entry that way. For every other kind the package does not say what a document
without the part should become, so the read step leaves it; that includes headers, footers, notes,
comments, the glossary, OLE objects and an internal attached template pointing outside the package,
and a session then fails on it as it always has. A hyperlink is never a part: an internal hyperlink
to `other.docx` beside the package is kept, and a session opens and saves it.
`OpenXmlMemoryStreamDocument` (comparison inputs, accept, conversion of a `WmlDocument`) keeps its
older tolerance unchanged from main except for hyperlinks, which it used to drop and now keeps: it
drops a relationship to any part System.IO.Packaging cannot see before the SDK loads the package,
which takes an untyped part nothing types (an OLE `.bin`: the relationship goes, and its zip entry
stays behind as an unreachable untyped entry), an internal attached template outside the package,
and an absent header with them. The comparison engine rebuilds the references its output needs;
`AcceptRevisions` writes the dangling `w:headerReference` back, as on main. External targets are
never resolved. Content types are repaired only for the fixed-type kinds and for fonts, images and
thumbnails, so a hyperlink or media reference is never retyped. A dropped relationship's reference
stays unresolved: `GetSemanticChanges`' package preflight rejects it on both sides, and verifying an
edit to such a document reports the semantic comparison as unavailable.

**Code.** `PackageOpenRepair.Repair`, in the reading funnel
`StrictOoxmlNormalizer.NormalizeForReading` (used by `DocxSession`, `GetTransitionalBytes()`,
`HtmlConversionOps` and the DocxDiff compatibility probe). The `WmlDocument` type probe falls back
to the funnel when the package relationships cannot be parsed, so a package-level duplicate Id also
opens for compare, accept and conversion of a `WmlDocument`. Before it, the only repair was
`OpenXmlMemoryStreamDocument.DropDanglingRelationships`, which reads through System.IO.Packaging, so
it saw an untyped part as missing and dropped its relationship, leaving the font unreachable; the
read step now types such a part first, and the older drop no longer touches hyperlinks. The required
content types are `PackageOpenRepair.FixedContentTypes`, checked against the SDK's typed parts by
`PackageOpenRepairTests`; fonts and images take the SDK's `FontPartType`/`ImagePartType` type for
the extension, plus the image extensions those do not name (`.jpeg`, `.jpe`, `.emz`, `.wmz`,
`.wdp`). A part is matched to the zip entries as System.IO.Packaging names them, and an added
Override names the part. A package is first checked from scans of its relationships and
content-types parts that build no tree; one that needs a repair is planned again from its parsed
parts, so a scan that misreads a layout can cost a parse but cannot misplace an edit, and a
content-types part that does not parse leaves the package unrepaired. A package that needs none of
this is read as the same array. Tests: `PackageOpenRepairTests`, `DocxDiffPackageToleranceTests`.

**Verification of repaired outputs.** `RedlineReversibilityVerifier` reads the raw packages it is
given. For (a), (b) and (d) it refuses the unrepaired baseline at its manifest preflight, as it did
before. For (c) the repaired content type is a real package difference, so accept and reject each
report the retyped part as `Modified` beside the engine's usual settings, styles and webSettings
divergences. A session's delivery receipt identifies the caller's own opening bytes, so it refuses a
source whose manifest has error findings ((a), (b), (d)) as before; for (c) an unedited session's
receipt lists no package change. `DeliverableVerifier` inspects a baseline both as given and as the
read step reads it: the Word-level analysis and semantic comparison use the read form, and a finding
either form shows is pre-existing, so an edit to a repaired input is not charged with the input's
own defects. The baseline's reported identity stays the caller's bytes.

## Inline content controls: cached content vs. data-bound values (#1386)

The markdown projection, `Grep` and the HTML render all read an inline content control's cached
`w:sdtContent` runs; since #1386 the projection prints them in place, placeholder text included
(before, it left every inline `w:sdt` out). ECMA-376 makes `w:sdtContent` the control's current content and `w:showingPlcHdr` the
only marker that it is placeholder text. For a **data-bound** control (`w:dataBinding` naming a
custom XML part by `w:storeItemID`), LibreOffice does not show the cached runs: on import it
replaces them with the value from the custom XML part.

Reproducer (authored for this entry, LibreOffice 25.8.7.3, `soffice --headless --convert-to txt`):

```xml
<!-- word/document.xml; customXml/item1.xml holds
     <record><name>stored name</name><due>2025-06-07</due><box>true</box></record>
     and its itemProps1.xml declares ds:itemID="{00000000-0000-0000-0000-000000000001}" -->
<w:p><w:r><w:t xml:space="preserve">Text: </w:t></w:r>
  <w:sdt><w:sdtPr><w:id w:val="101"/>
      <w:dataBinding w:xpath="/record[1]/name[1]" w:storeItemID="{00000000-0000-0000-0000-000000000001}"/>
      <w:text/></w:sdtPr>
    <w:sdtContent><w:r><w:t>cached name</w:t></w:r></w:sdtContent></w:sdt></w:p>
<!-- likewise: a w:date control (w:dateFormat d/MM/yyyy) bound to /record[1]/due[1] caching
     "cached date", a w14:checkbox control bound to /record[1]/box[1] caching "cached box", and an
     unbound w:showingPlcHdr text control caching "cached prompt" -->
```

| Control | Word | LibreOffice | Docxodus (projection / HTML) |
|---|---|---|---|
| bound text | unverified | `stored name` | `cached name` / `cached name` |
| bound date | unverified | `7/06/2025` (store value, reformatted) | `cached date` / `cached date` |
| bound checkbox | unverified | `true` (store value as text) | `cached box` / `cached box` |
| placeholder text | unverified | `cached prompt` | `cached prompt` / `cached prompt` |
| same bound controls, no custom XML part | unverified | cached text | cached text |

Analysis: LibreOffice resolves the binding against the store when the part exists and falls back
to the cached runs when it does not. Word may likewise refresh a bound control from its custom XML
part when it opens the document; that was not verified here. Docxodus does
not evaluate data bindings anywhere: the projection, `Grep` and the HTML render all read the cached
content, so they show the same value, though a bound control whose store disagrees with its cache can
render differently in LibreOffice. (They are not identical strings in every shape: `Grep`'s flat text
also counts a text box anchored inside a control's run, which the projection keeps out of the
host line, as it does for a text box in a run outside any control.)

Code: `WmlToMarkdownConverter.GroupInlineRuns` (inline `w:sdt`/`w:smartTag` walk), and the HTML
render's control removal `MarkupSimplifier.RemoveCustomXmlAndContentControlsTransform`. Fix: none needed for #1386;
evaluating bindings would be a separate feature.

### Move-source text and Word opening (#1420)

A paragraph moved by comparison can contain either carrier under its source wrapper:

```xml
<w:moveFrom w:id="1" w:author="Reviewer"><w:r><w:delText>Moved text</w:delText></w:r></w:moveFrom>
<!-- Word's Compare uses w:t in the same position. -->
<w:moveFrom w:id="1" w:author="Reviewer"><w:r><w:t>Moved text</w:t></w:r></w:moveFrom>
```

| Consumer | Observed behavior |
|---|---|
| Word for Microsoft 365 desktop | The issue reporter observed that the first form failed to open, while replacing `w:delText` with `w:t` opened and showed a move. |
| Word Online | Both current-main and corrected comparison and consolidation outputs opened and displayed the move in the authored benchmark case; this did not reproduce the reported desktop failure. |
| LibreOffice | The reporter observed that it opened the first form; the corrected case also opens and renders. |
| Docxodus | Compare, Consolidate and tracked `MoveBlock` previously converted source-move text and field instructions to deletion carriers. `IrMarkupRenderer.WrapRunLevel` and `DocxSession.MarkParagraphContentAndMark` now reserve that conversion for `w:del`, retaining `w:t` and `w:instrText` in `w:moveFrom`. |

The source move is still removed on accept and restored on reject. The desktop observation is
reported in the issue; the Word Online check is not evidence that the desktop behavior was reproduced.

### Equation edits following tabs (#1421)

The equation is opaque to word-level comparison. Its source carrier must still belong to the equation's
own edit, even though both it and a preceding tab have zero width in public diff character offsets:

```xml
<w:r><w:t>III.</w:t><w:tab/></w:r>
<m:oMath><m:r><m:t>old</m:t></m:r></m:oMath>
<!-- Revision changes only old to new. -->
```

| Consumer | Observed behavior |
|---|---|
| Word for Microsoft 365 desktop | The issue reporter expected the inserted equation to have revision ownership, as in the space-separated control. No desktop verification was available in this session. |
| Word Online | On October 29, 2026, both the original output and the space-separated control retained both equations after Reject All. Correcting the missing insertion wrapper did not change that web behavior. This is a limitation of this Word Online check, not proof of desktop round-trip behavior. |
| LibreOffice 25.8.7.3 | Authored n-ary equation redlines retained both alternatives after accept and reject, including the space control. Those specific consumer checks are declared unsupported in the fidelity benchmark; independent XML resolution and schema validation remain mandatory. |
| Docxodus | The original renderer assigned both atoms to the same character boundary, leaving the new equation bare. Reader-owned rendering positions now keep the tab stable, put the old/new equations under deletion/insertion ownership, and restore the respective input on reject/accept. |

`IrReader` retains final source contributions in `IrSourceContent`; `IrMarkupRenderer` converts tokens and
source slices to the same private coordinate. The public text-offset contract remains unchanged.
The regression suite checks simple and n-ary equations, Compare and Consolidate, source content order,
range endpoints, paragraph splitting/merging, and Open XML validity. Word Online is not used as a desktop
Word oracle for this behavior.

### Behind-text placement and explicit picture wrapping (#1444)

The drawing's text-wrapping instruction remains meaningful when `behindDoc="1"`:

```xml
<wp:anchor behindDoc="1" simplePos="0" relativeHeight="1"
           locked="0" layoutInCell="1" allowOverlap="1">
  <!-- Required position, extent and graphic children omitted here. -->
  <wp:wrapSquare wrapText="right"/>
</wp:anchor>
```

| Consumer | Behavior and evidence |
|---|---|
| Word, documented | Microsoft's Open Specifications support clarification says explicit top/bottom wrapping takes precedence over `behindDoc`. Desktop Word was not run for these examples. |
| LibreOffice | An original 140pt-wide rectangle with square wrapping and `behindDoc="1"` shifts the first word from x=36.1pt to x=185.2pt. Changing the wrapping to `wrapNone` leaves it at x=36.1pt. |
| Docxodus | `ApplyAnchorTextWrap` uses shared absolute placement only for `wrapNone`; explicitly wrapping pictures retain their existing exclusion, including behind-text pictures. Native and public PDF controls cover both z-orders. |

Treating every behind-text picture as nonwrapping incorrectly bypassed that exclusion.
The page-background fix therefore tests the wrap element, rather than using z-order as a
substitute. [Microsoft's clarification](https://learn.microsoft.com/en-us/answers/questions/195851/behinddoc-%28wp-wraptopandbottom%29-%28w10-wrap%29-style-m)
also distinguishes DrawingML choice content from its legacy VML fallback; the two are alternative
representations, not competing instructions to combine.
## Date controls hold a calendar day, re-read from their text on save (#1842)

A `w:date` content control records its value twice: the visible runs in `w:sdtContent`, and
`w:date/@w:fullDate`. The schema types `w:fullDate` as an `xsd:dateTime`, so a writer can store any
instant, but the desktop word processor (build 16.0.20326) treats the control as holding a calendar
day: it writes the day at midnight UTC, keeps no time of day, and when it saves a document it
re-derives `w:fullDate` from the visible text.

```xml
<w:sdt><w:sdtPr><w:id w:val="101"/>
    <w:date w:fullDate="2026-12-14T23:00:00Z"><w:dateFormat w:val="d MMMM yyyy"/><w:lid w:val="en-GB"/>
      <w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date></w:sdtPr>
  <w:sdtContent><w:r><w:t>2026-12-15</w:t></w:r></w:sdtContent></w:sdt>
```

Filling a control (`SetContentControlDate`, default display text):

| Input | Docxodus before | Docxodus after | Desktop word processor (build 16.0.20326) |
| --- | --- | --- | --- |
| `2026-12-15` on a host at UTC+1 | `2026-12-14T23:00:00Z`, text `2026-12-15` | `2026-12-15T00:00:00Z`, text `2026-12-15` | a date typed or chosen as 15 December is stored as `2026-12-15T00:00:00Z` |
| `2032-03-04T01:00:00+05:00` | `2032-03-03T20:00:00Z`, text `2032-03-04` | `2032-03-04T00:00:00Z`, text `2032-03-04` | re-saving the "before" output stores `2032-03-04T00:00:00Z` |
| `DateTimeOffset` 4 March 2032 00:00 at +01:00 | `2032-03-03T23:00:00Z` | `2032-03-04T00:00:00Z` | — |

Re-saving stored values with the desktop word processor (fresh one-control documents, host at UTC-6):

| Stored `w:fullDate` | Visible text | Saved `w:fullDate` |
| --- | --- | --- |
| `2026-12-14T23:00:00Z` | `2026-12-15` | `2026-12-15T00:00:00Z` |
| `2026-12-20T00:00:00Z` | `15 December 2026` | `2026-12-15T00:00:00Z` |
| `2026-12-15T16:30:00Z` | `2026-12-15` | `2026-12-15T00:00:00Z` |
| `2026-12-15T00:00:00` (no offset) | `2026-12-15` | `2026-12-15T00:00:00Z` |
| `2034-06-16T16:30:00Z` | `Garden inspection` | none: the attribute is dropped |

LibreOffice Writer 25.8.7.3 showed the same date for the previous-day and midnight values
(docx-fidelity-bench PR #262), as it shows the cached text. On open the desktop word processor does
not reformat existing text either: an ISO `2026-12-15` stays as written. A date typed into the control
is shown in the control's own format and language (`d MMMM yyyy` gives `15 December 2026` for `en-GB`
and `15 Dezember 2026` for `de-DE`) and stored at midnight UTC.

Analysis: in the desktop word processor the visible text is the value. A stored instant whose UTC day
differs from the displayed day is corrected the next time it saves the document, but any reader that
trusts `w:fullDate` in the meantime (a data binding or another application) gets the wrong day, and a display text that is not a date loses the stored value altogether. Docxodus converted
every value to its UTC instant, so any non-zero offset could move the stored day: a date-only input
parsed at the host's offset, an explicit offset, or a `DateTimeOffset` from a C# caller.

Fix: `DocxSession.SetContentControlDate` writes the value's own calendar day, the one its default
display text shows, as `yyyy-MM-ddT00:00:00Z`, and `DocxSessionOps.SetContentControlDate` parses an
input without an offset as UTC so the host's time zone no longer matters. Tests: `ContentControlDateTests`.

### Default display text (#1851)

With no display text, Docxodus now shows the day as the desktop word processor shows a date typed into
the control. These are its displays for 15 December 2026, which `ContentControlDateText` reproduces:

| `w:dateFormat` | `w:lid` | `w:calendar` | Desktop word processor (build 16.0.20326) | Docxodus |
| --- | --- | --- | --- | --- |
| `dddd, d MMMM yyyy` | `en-GB` | `gregorian` | Tuesday, 15 December 2026 | same |
| `dddd, d. MMMM yyyy` | `de-DE` | `gregorian` | Dienstag, 15. Dezember 2026 | same |
| `d MMMM yyyy` | `pl-PL` | `gregorian` | 15 grudnia 2026 (genitive month) | same |
| `yyyy年M月d日` | `ja-JP` | `gregorian` | 2026年12月15日 | same |
| `'Due' d MMM yy` | `en-GB` | `gregorian` | Due 15 Dec 26 | same |
| `d MMM yyyy \x` | `en-GB` | `gregorian` | 15 Dec 2026 \x (a backslash is literal) | same |
| `M/d/yyyy h:mm am/pm` | `en-US` | `gregorian` | 12/15/2026 12:00 AM (either case gives `AM`) | same |
| `d MMMM yyyy` | none (even with a German document default language) | `gregorian` | 15 December 2026 (US English) | same |
| none | `en-GB` | `gregorian` | 15/12/2026 (the language's short date) | same |
| `d MMMM yyyy` | `en-GB` | none | 15 December 2026 (Gregorian) | same |
| `dd/MM/yyyy` | `ar-SA` | `hijri` | 06/07/1448 | 2026-12-15 |
| `d MMMM yyyy` | `th-TH` | `gregorian` | 15 December 2026 (English month names) | 2026-12-15 |
| none | `th-TH` | `gregorian` | 15/12/69 (Buddhist year) | 2026-12-15 |
| `dd MMMM yyyy` | `ar-SA` | `gregorian` | 15 كانون الأول 2026 (a Levantine month name) | 2026-12-15 |

Docxodus formats only the Gregorian calendar, and only for a language whose usual calendar is the
Gregorian one. For the others the reference application switches between calendar variants (English
month names, a Buddhist year in the short date, a Levantine month name) that the formatter does not
model, so they keep the ISO day, which the reference application reads back as the right day. The browser build runs in globalization-invariant
mode and has month and day names only in English. There an English or all-number picture still formats as
above, and a picture that needs another language's names (or a control with no picture, whose short date
depends on the language) shows the ISO day.

## Raised inline text boxes can paint above the body margin

An inline DrawingML text box inside a run with `<w:position w:val="48"/>`
can paint above the body text band while remaining inside the paper. An independently
authored 180×36pt box on a 432×576pt page with 36pt margins demonstrates this with one
label and a following body paragraph. The box has explicit zero insets and `a:noAutofit`.

| Output | Ordinary label y | Raised label y | Following paragraph y |
| --- | ---: | ---: | ---: |
| LibreOffice reference | 36.508pt | 8.908pt | 72.490pt |
| Docxodus after placement fix | 35.807pt | 11.807pt | 72.091pt |
| Docxodus before fix | visible | rejected as missing source text | visible |

These are extracted glyph bounds, not a claim of exact reference parity; Word was not
measured. Both successful renderers retain the following paragraph's position. The shared
paginator now preserves the inline flow slot and promotes the raised box into page coordinates,
using the same source ownership and inherited presentation handling as floating objects.
The box's internal clipping and the paper boundary remain active. An intervening authored
clip or unsupported transform keeps the existing completeness failure instead of escaping it.

## Vertical merges follow grid columns, not physical cell positions (#1489)

These two rows merge the same third grid column even though its physical cell index changes
(paragraphs, widths and the three-column `tblGrid` are omitted for brevity):

```xml
<w:tr>
  <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><!-- TopLeft TopRight --></w:tc>
  <w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><!-- MergedLabel --></w:tc>
</w:tr>
<w:tr>
  <w:tc><!-- BottomLeft --></w:tc><w:tc><!-- BottomRight --></w:tc>
  <w:tc><w:tcPr><w:vMerge/></w:tcPr><!-- empty paragraph --></w:tc>
</w:tr>
```

| Consumer | Observed behavior |
|---|---|
| Word | No fresh capture claimed. |
| LibreOffice 25.8.7.3 | Preserves the merged third column across both rows, including multi-column and `gridBefore` variants. |
| Docxodus before fix | Matches physical cell indexes, emits `rowspan="1"`, and discards the continuation. |
| Docxodus after fix | Matches the shared logical interval and emits `rowspan="2"`; omitted starter columns retain their positions. |

`TableGridModel.VerticalMergeSpans` follows adjacent rows in one pass, reusing the wrapper-aware
row/cell traversal. `ProcessTableCell` suppresses only matched continuations; orphan or mismatched
continuations retain their text as ordinary cells. `ProcessTableRow` emits empty cells for omitted
columns beyond the table's common omitted prefix. When every visible cell in that row spans later
rows, an invisible first-line box preserves its minimum height using the first starter's font,
spacing and cell padding. Later, larger starters do not enlarge that box: independent mixed-font
LibreOffice controls show that source order matters. The box neither widens the table nor enters
PageMap. A standalone row or cell fragment has no table
grid context and retains its ordinary content. The paired benchmark independently checks full
PDF text, column placement and the delivered HTML's merge span.

An omitted-prefix row containing only matched continuations uses its first empty paragraph for
the same minimum-height box. Leaving just a positive border sliver can pass a geometry guard
while still losing the row's line pitch; the benchmark therefore also checks following-text placement.


## Legacy form metadata lives inside the field's begin character (#1480)

A valid legacy form stores `w:ffData` under `w:fldChar`, not beside it in a run. Its
cached result may be absent or stale. For example, this checkbox is explicitly unchecked
although its default is checked; its fixed size is 10 pt (20 half-points):

```xml
<w:r><w:fldChar w:fldCharType="begin"><w:ffData>
  <w:name w:val="ExampleCheck"/>
  <w:checkBox><w:size w:val="20"/><w:default w:val="1"/><w:checked w:val="0"/></w:checkBox>
</w:ffData></w:fldChar></w:r>
<w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

A dropdown uses the same field scaffolding with `FORMDROPDOWN` and, for example:

```xml
<w:ddList>
  <w:result w:val="1"/><w:default w:val="0"/>
  <w:listEntry w:val="Amber rack"/><w:listEntry w:val="Copper bin"/>
</w:ddList>
```

The selected index is zero-based. An absent or out-of-range selection falls back to the
default index, then the first entry. See the SDK's ISO descriptions of
[selection](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.dropdownlistselection?view=openxml-3.0.1)
and [default](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.defaultdropdownlistitemindex?view=openxml-3.0.1).
[Fixed size](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.formfieldsize?view=openxml-3.0.1)
is in half-points; automatic size uses the field character's font.

| Case | Word | LibreOffice 25.8.7.3 | Docxodus before / after |
|---|---|---|---|
| Four checkbox defaults/explicit overrides | Not captured | Unchecked, checked, unchecked, checked | Missing / all four visible with read-only accessible state |
| Automatic 11 pt, fixed 10/14 pt boxes | Not captured | All four painted outlines measured about 10.15 pt | Missing / honors declared fixed size and automatic font size |
| Metadata-only dropdown in body/header/footer | Not captured | Selected/default text appears once | Missing / appears once |
| Matching cached dropdown and complete FORMTEXT | Not captured | Cached content displayed | Unchanged; both benchmark controls retain identical HTML and page pixels |
| Long selection before a left tab | Not captured | RouteTail begins at 360.1 pt | Metadata-only tail at 216 pt / 396 pt, matching the unchanged cached control |

The last row preserves a pre-existing default-tab/provider difference: both Docxodus cached
and synthesized results advance the tail to 396 pt. The benchmark requires the tail to remain
after the selected text, not exact LibreOffice tab parity. The four original cases and their
controls are `fields-legacy-*` in the paired fidelity bench. Its checkbox contract measures
painted outlines, checked/unchecked interiors, fixed size and caption alignment in addition
to accessibility state; PDF text cannot prove the presence of a non-text box.

`WmlToHtmlConverter.NormalizeFieldResults` resolves complete, independently annotated field IDs
after formatting assembly and before empty-paragraph/tab processing. Only result leaves owned
by that field are replaced, preserving styled runs and range/revision markers. Nested fields
inside an outer instruction stay hidden, and a deleted result is not recreated outside its
deletion. A bounded prescreen avoids annotating unrelated stories; disabled running stories
are skipped. Complete FORMTEXT caches remain unchanged, and unsupported metadata uses the
existing placeholder policy.

Checkboxes use CSS borders, including both diagonals, rather than font glyphs unavailable in
Liberation Serif. A zero-width whitespace strut keeps graphic-only runs on the text baseline
under exact spacing. Borders survive background-free printing and forced-colors mode; the
three Chromium PDF captures have identical decoded page pixels. This is static rendering,
not an editable form control.


## Property fields and page-dependent running headings (#1481)

A simple field may have no cached result, while a complex field's cache may itself contain another
field. These represent the same read-only title lookup when `docProps/core.xml` contains a title:

```xml
<w:fldSimple w:instr="DOCPROPERTY Title"/>
<w:r><w:fldChar w:fldCharType="begin"/></w:r>
<w:r><w:instrText>TITLE</w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:t>Stale title</w:t></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

An explicit empty title differs from an absent property. Docxodus clears the former and preserves
and diagnoses the latter. `w:fldLock="true"` keeps a stored property/style result, even when marked
dirty. Nested fields inside an outer instruction contribute neither visible text nor note ordinals.
Microsoft documents [TITLE](https://support.microsoft.com/en-us/word/field-codes-title-field) and
[DOCPROPERTY](https://support.microsoft.com/en-us/word/field-codes-docproperty-field); TITLE's
property-writing argument is deliberately outside the read-only resolver.

A header can reference a paragraph style shared by headings on different pages:

```xml
<w:style w:type="paragraph" w:styleId="Chapter">
  <w:name w:val="Juniper Chapter"/>
</w:style>
<!-- Main document paragraph -->
<w:p><w:pPr><w:pStyle w:val="Chapter"/></w:pPr><w:r><w:t>BIRCH SECTION</w:t></w:r></w:p>
<!-- Header paragraph -->
<w:p><w:fldSimple w:instr='STYLEREF "Juniper Chapter"'>
  <w:r><w:t>ALDER SECTION</w:t></w:r>
</w:fldSimple></w:p>
```

The shared header cache cannot answer both pages. Resolution must follow the page's source headings,
then measure the resulting header before assigning body space. A long heading can move its own
source to another page, so substitution after pagination is insufficient. A genuine oscillation
(for example a kept heading that alternately fits and does not fit under its own expanded header)
is refused explicitly. Splittable column groups and oversized pictures first use their existing
reflow/fitting policies against the actual page band.

| Original two-page fixture | Word | LibreOffice 25.8.7.3 | Docxodus before / after |
|---|---|---|---|
| Uncached STYLEREF in header/footer | Not captured | ALDER then BIRCH | Blank / ALDER then BIRCH |
| Both caches contain ALDER | Not captured | ALDER then BIRCH | ALDER on both pages / ALDER then BIRCH |
| Locked cache contains LOCKED REGISTER | Not captured | Updates to ALDER then BIRCH despite lock | LOCKED REGISTER on both pages / unchanged |

The locked case is a diagnostic/control, not a LibreOffice parity claim. The three original packages
pass Open XML SDK 3.5.1 validation. Browser regressions cover first/last matching paragraphs,
forward/preceding fallback, style scope, split headings, story variants, numbering restarts,
actual page-band geometry and explicit nonconvergence. No fresh Word rendering is claimed.

## Independent text stories in VML groups (#1482)

A `w:pict` can contain several textboxes. Each owns its own `w:txbxContent`; taking the first
descendant loses later labels before pagination can see them. In this minimal group, the physical
frame is 300 × 100 pt and the child space is 600 × 200 units, beginning at (100, 200):

```xml
<w:pict><v:group style="width:300pt;height:100pt" coordorigin="100,200" coordsize="600,200">
  <v:shape style="left:100;top:200;width:240;height:56">
    <v:textbox inset="0,0,0,0"><w:txbxContent><w:p><w:r><w:t>ALDER</w:t></w:r></w:p></w:txbxContent></v:textbox>
  </v:shape>
  <v:shape style="left:400;top:300;width:240;height:56">
    <v:textbox inset="0,0,0,0"><w:txbxContent><w:p><w:r><w:t>BIRCH</w:t></w:r></w:p></w:txbxContent></v:textbox>
  </v:shape>
</v:group></w:pict>
```

The boxes are 120 × 28 pt, at offsets (0, 0) and (150, 50). Nested groups compose their own
origin and scale. LibreOffice treats point-suffixed child coordinates like unitless coordinates
within this space. An omitted group `coordsize` is 1000 × 1000, as specified by the group template
in the [VML submission](https://www.w3.org/TR/1998/NOTE-VML-19980513); the shape element's
different default does not apply.

| Original one-page fixtures | Word | LibreOffice 25.8.7.3 | Docxodus before / after |
|---|---|---|---|
| Body or header group with ALDER and BIRCH | Not captured | Both labels at their separate positions | ALDER only / both labels at their separate positions |
| Separate page-anchored boxes control | Not captured | Both labels, with its default text inset | Both labels; complete page rasters unchanged |
| Omitted versus explicit 1000-unit group size | Not captured | Identical positions | Wrong default / identical positions |
| Group rotated 90 degrees | Not captured | Rotated placement | Silently unrotated / explicit unsupported-layout diagnostic |

The native separate-box control applies a roughly 4.4 pt text inset despite `inset="0,0,0,0"`;
Docxodus continues to honor the zero inset. This existing difference is not a group regression.
Rotation, flips and center-coordinate overrides remain unsupported, including at nested levels.
Their descendants cannot claim authored clipping or off-page placement exemptions from approximate
geometry. DrawingML group text handling is unchanged.

`ProcessVmlMembers` traverses the selected compatibility branch and sends each member through
the shared image/textbox paths. A source inventory on the host paragraph independently names
the selected textbox paragraphs. Actual successful image representations suppress alternative
text inventories; a missing image or null image callback keeps the text fallback. The paginator
requires these source identities even when conversion omitted their HTML. Unused running-story
variants remain outside the current page's completeness check.

## Ruby keeps two text layers and reserves the annotation raise (#1483)

```xml
<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="12"/>
  <w:hpsRaise w:val="22"/><w:hpsBaseText w:val="22"/><w:lid w:val="en-US"/></w:rubyPr>
  <w:rt><w:r><w:t>reading</w:t></w:r></w:rt>
  <w:rubyBase><w:r><w:t>CEDAR</w:t></w:r></w:rubyBase>
</w:ruby></w:r>
```

| Original fixture | Word for the web | LibreOffice 25.8.7.3 | Docxodus before / after |
|---|---|---|---|
| 11pt base, 6pt guide, raise 11pt | Both strings; baselines 11pt apart | Both strings above/below | Annotation lost / both strings, baselines 11pt apart |
| Same source with raise 0pt | Both strings on the same baseline | Same geometry as its 11pt-raise rendering | Annotation lost / baseline distance zero |
| Plain-run control | Not captured | Both strings | Both strings; local complete-page rasters unchanged |
| Multiple formatted base runs | Not captured | Both layers, with base formatting | Annotation lost / both layers, with run formatting |

Word exports were captured through the web UI from original authored inputs on 2026-10-31.
Word substituted Times New Roman for requested Liberation Serif, so these establish raise behavior,
not a font-matched fidelity reference. Word's PDF export failed for the 22pt-raise variant.
LibreOffice ignores the tested raise values (0, 6, 11, 22pt), so it cannot adjudicate that property.
It also ignores `hps` when the annotation run has no explicit size, and retains only the last
annotation run in the tested multi-run guide. The independent benchmark therefore uses an explicit
guide size and multiple base runs; public-export regressions separately cover multi-run guides.
For the independently authored `ruby-multiple-base` benchmark, Word centers `needle` over the
combined bold/plain `LARCH` base (guide center 115.30pt, base center 115.18pt). Docxodus agrees;
LibreOffice puts the guide at the first run's left edge. This Word capture also substituted Times
New Roman. The benchmark gates the shared base geometry and complete text, and treats
LibreOffice's multi-run guide x-position as diagnostic rather than an oracle.

The converter previously read only `rubyBase.Value`, losing `rt` entirely. `ProcessRuby` now
projects both layers through ordinary run conversion. OOXML gives `hps` precedence over reading
run sizes, including complex-script sizes; explicit base sizes take precedence over `hpsBaseText`.
Size resolution precedes formatting assembly so those distinctions survive.

Native HTML ruby is wrapped as an atomic inline pair. Its measured baseline distance is adjusted
once before pagination, and its signed height contribution follows the authored raise. Long body
and note paragraphs can split around the pair. Table coverage is continuation between short rows,
not splitting a single oversized cell paragraph. Exact-spaced, tabbed, bidi, shifted/scripted and
vertical-alignment variants retain complete readable fallback text and a diagnostic. Nested
fallback runs do not independently correct the exact-line baseline or enlarge its line boxes.

Tagged PDF preserves the pair's association and semantic order: Chromium 143 uses a `NonStruct`
subtree for the pair, while Chrome 155 emits `Ruby`/`RT` roles for the same HTML. Raw PDF
paint/operator order may place annotation text later; consumers should use the structure tree
or geometric reading order rather than assuming paint order is reading order.

Chromium 143 prints relative-positioned glyph baselines at whole CSS pixels even when the DOM
retains fractional positioning. The 11pt fixture measures 10.992pt in the DOM and 10.5pt in its
PDF; public-export tests allow one CSS pixel (0.75pt) in PDF baseline distance while retaining
0.05pt DOM tolerance. Zero/22pt cases reject an omitted correction. This is a documented print
precision limit, not a claim of exact Word geometry.

### TIFF and WMF need browser image normalization

Issue #1484 used original Cypress rectangle/ellipse graphics. A TIFF can be a valid image
part yet remain undecodable by Chromium; an accepted package MIME type does not establish
browser support. The same DrawingML relationship can point to either TIFF or WMF:

```xml
<!-- image part content type: image/tiff or image/x-wmf -->
<wp:inline>
  <wp:extent cx="914400" cy="609600"/>
  <wp:docPr id="1" name="CypressGeometry"/>
  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
    <pic:pic><pic:blipFill><a:blip r:embed="picture"/>
      <a:stretch><a:fillRect/></a:stretch></pic:blipFill></pic:pic>
  </a:graphicData></a:graphic>
</wp:inline>
```

The equivalent legacy carrier is `<w:pict><v:shape style="width:72pt;height:48pt">`
with `<v:imagedata r:id="picture"/>`. The related part belongs to its body/header story.

| Case | Word for the web | LibreOffice 25.8.7.3 | Docxodus |
| --- | --- | --- | --- |
| Original placeable WMF rectangle/ellipse | Fresh PDF capture paints both outlines | Paints both outlines | Previously `[WMF IMAGE]`; now static SVG |
| Identical PNG/TIFF pixels | Fresh PDF capture paints the graphic | Both paint the same graphic | PNG unchanged; TIFF normalized to PNG with identical rendered pixels |
| WMF picture stretched to twice its height | Fresh DrawingML capture stretches the complete outline: 3pt vertical edges, 6pt horizontal edges | Keeps a uniform 3pt outline | SVG transforms the complete painted graphic, matching Word's scaling |
| WMF window x scales 0.5, 1 and 2 | Fresh captures exclude 2, 1 and 0 logical units from right bounds; pen scales on both axes | Uses different ellipse center rounding and uniform pen scaling | Resolves device-pixel exclusion before transforming logical shapes and paint |
| Visible zero-width WMF pen | Fresh PDF uses a printer-device hairline (about 0.14pt before picture scaling) | Device-dependent | One CSS pixel, as EMF cosmetic pens (#1706; was an unsupported-content diagnostic) |
| Grouped VML image sizing | Not measured; the diagnostic VML carrier printed a linked-image error | Uniform pen width follows horizontal scale | Uses the same transformed image as DrawingML; carrier placement is tested separately |
| Unsupported TIFF colorimetry or WMF records | Not measured | Provider-dependent | Explicit placeholder/warning; strict export refuses it |

Word substituted Times New Roman for requested Liberation Serif in these captures; this is
image-behavior evidence, not a font-matched whole-page oracle. Source and capture hashes are
retained with the issue evidence outside version control.

`WmlToHtmlConverter.Images.cs` handles both image carriers and delegates to the bounded
`Internal/TiffImage.cs` and `Internal/WmfImage.cs` decoders. TIFF normalization applies the
orientation and unpremultiplies associated alpha before encoding PNG. Unknown colorimetry is
reported rather than silently treating calibrated samples as sRGB. For a WMF window scale
`sx`, Word excludes `truncate(1 / sx)` logical units from the right edge; the y rule is
equivalent. A five-image native diagnostic pinned both rectangle endpoint parities, ellipse
bounds, solid brushes and pen widths. For example, rectangle `(8,8)-(42,24)` ends at x=40,
41 and 42 at x scales 0.5, 1 and 2. An SVG transform maps both logical geometry and paint;
later picture stretching also stretches the outline. LibreOffice instead shifts a thick-pen
ellipse's integer center and keeps its pen uniform, so it is not the geometry oracle here.

The SVG viewBox retains the unrounded physical size. Only its width/height attributes round
up to positive intrinsic dimensions. Bounds that collapse after device-pixel exclusion reject
the whole image, including previously decoded shapes. A visible zero-width pen first did too, so
that a printer-specific hairline would not silently become a different stroke; since #1706 it draws
one CSS pixel wide, as an EMF cosmetic pen does, because PowerPoint's WMF export outlines shapes
with such pens and refusing them kept those pictures as placeholders. That is a screen pixel, not
the printer hairline above.

The supported subsets and bounds follow [TIFF 6.0](https://www.itu.int/itudoc/itu-t/com16/tiff-fx/docs/tiff6.pdf)
and Microsoft's [WMF format](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-wmf/).
The converter's image contract documents remaining format exclusions. Native facade tests,
CLI embedded/extracted output tests, and public HTML/PDF export tests cover these paths.

## Continuous sections can change margins on a shared page (#1486)

The section properties ending the first paragraph describe the preceding section; the final
`sectPr` below starts a continuous section with a different left margin:

```xml
<w:p><w:pPr><w:sectPr>
  <w:pgSz w:w="12240" w:h="15840"/>
  <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
</w:sectPr></w:pPr><w:r><w:t>SequoiaBefore</w:t></w:r></w:p>
<w:p><w:r><w:t>SequoiaAfter</w:t></w:r></w:p>
<w:sectPr><w:type w:val="continuous"/>
  <w:pgSz w:w="12240" w:h="15840"/>
  <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="2880"/>
</w:sectPr>
```

| Original diagnostic | Word for the web | LibreOffice 25.8.7.3 | Docxodus |
| --- | --- | --- | --- |
| Short left-margin change, 72→144pt | One page; second paragraph starts at x144pt | One page; retains x72pt | Previously two pages; now one with section-specific x144pt |
| Top margin 72→144pt with spilling text | Shared page starts at y72pt; next body page starts at y144pt | Continuous flow | Previously forced a fresh page; now retains the shared page's body band |
| Bottom margin 72→144pt with long text | Shared page fills to its old bottom; later pages use the higher bottom boundary | Continuous flow | Same page-ownership distinction as the top margin |
| Explicit `nextPage` or changed paper width | Two pages | `nextPage`: two; paper-width probe: one | Both remain page boundaries |
| Later-section margin/column image anchors | Margin-relative x72pt; column-relative x144pt | Not captured for this diagnostic | Resolves page margins and the section column independently |
| A 600pt inline image following a top-margin change | One page; image stays 600pt high | Not captured for this diagnostic | Retains the authored image when it fits the shared page |
| Note cited only after the left-margin change | Note stays at page x72pt but wraps more narrowly | Not captured for this diagnostic | Note shell carries the citing section width, capped by the page band |

Fresh Word PDFs bind the original inputs and output hashes in the issue evidence. Word
substituted Times New Roman for Liberation Serif, so these captures establish section and
image behavior rather than font-matched page fidelity. The 750-label left/right probes have
three Word pages; the top-margin probe has two. The longer bottom-margin probe fills the
first page to ink y717.10pt, then the next page to y641.33pt. Those absolute text baselines
depend on the captured font; the section ownership rule does not.

The paired 100-label note captures differ only in the later left margin. Narrowing the body
changes the note from 17 lines to 20, while its left origin and final bottom stay fixed.
Widening the body to a zero left margin leaves every note word coordinate identical to the
same-margin control. This supports a note width bounded by both the citing section and the
physical page's note band. A 500-label continuation retains that narrow wrapping and the
original page origin across all three note pages; trailing note-only pages keep their owner.

`npm/src/pagination.ts` previously required all margins to agree before joining a continuous
page run. Runs now compare paper dimensions. Body blocks retain their source section through
cloning and fragmentation. One append helper supplies ordinary block containers with the
section width and horizontal offset in both physical pages and measurement hosts; it preserves
authored indents, collapsed spacing and float exclusion. Blocks following floats are measured
in the actual page prefix before admission, including when a later section widens the column.
Page ownership still selects vertical bands, running stories and numbering. Notes clone their
width from the registry shell in whole, partial and continuation forms; current-page note
measurement uses the owner's outer width, while fresh-page probes use the prospective owner.

## Omitted DrawingML fit at the paper edge (#1492)

On Letter paper, place a 160pt by 80pt box at x=60pt, y=750pt. Give it three
12pt lines followed by an empty deleted paragraph with 12pt space before it, and render
revision markup. The visible labels fit; the final paragraph marker is already off paper.
The minimal fit distinction is `<wps:bodyPr/>` versus
`<wps:bodyPr><a:noAutofit/></wps:bodyPr>`.

| Original probe | Word | LibreOffice 25.8.7.3 | Docxodus PDF |
| --- | --- | --- | --- |
| Omitted fit, paper edge | Not captured | All three labels on one page | Previously refused for the off-paper paragraph; now complete |
| Explicit fixed fit, paper edge | Not captured | All three labels on one page | Complete before and after |
| Omitted fit, y=60pt control | Not captured | All three labels on one page | Complete before and after |

Office resolves omitted fit through the [text-style hierarchy](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/2ba5f0a2-4823-4128-b168-0fd1e9997939),
as specified by its [noAutofit implementation note](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/c2e15906-2b97-4d4a-9cfa-96ca41635a6f).
Fixed fit alone does not establish internal clipping: omitted
[vertical overflow defaults to overflow](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.drawing.bodyproperties.verticaloverflow?view=openxml-3.0.1).
`ResolveDrawingTextBoxFit` therefore supplies one effective mode to geometry and placement
metadata, while `PaginationEngine` separately verifies that the original ink was off paper
and stayed at its authored position. Missing or ambiguous fit context cannot certify an
omission. Original geometry remains binding through viewer zoom and running-story copies.

## Physical-margin comments in a static PDF (#1490)

A margin column can scroll interactively, but its off-viewport text cannot be recovered from
an already printed PDF. This original repro uses Letter paper, 72pt margins, 12pt Liberation
Serif, and one body reference to a comment. Repeat the comment sentence with unique labels:

```xml
<w:p><w:commentRangeStart w:id="0"/><w:r><w:t>Maple inventory anchor.</w:t></w:r>
  <w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>
<!-- word/comments.xml -->
<w:comment w:id="0" w:author="Maple Reviewer" w:date="2026-10-31T12:00:00Z">
  <w:p><w:r><w:t>Maple0001 The cabinet keeps one blue folder for each route.
    ... Maple0900 The cabinet keeps one blue folder for each route. COMMENT END SENTINEL</w:t></w:r></w:p>
</w:comment>
```

| Original probe | Word | LibreOffice 25.8.7.3, PDF comments in margin | Docxodus physical-margin export |
| --- | --- | --- | --- |
| One paragraph, 30 labeled sentences | Not captured | One page, all 30 labels and tail | Previously one page with nine labels and no tail; now complete in an appendix |
| One paragraph, 900 labeled sentences | Not captured | One page, 38 labels and no tail | Previously one page with nine labels and no tail; now 11 pages with all 900 labels and tail |
| 30 separate comment paragraphs | Not captured | One page, 29 labels and no tail | Previously refused for a missing source anchor; now two pages with all 30 labels and tail |
| Hidden comments | Not captured | Default PDF omits comments | One unchanged body page |

LibreOffice captures explicitly use `ExportNotesInMargin=true`; its documented policy scales
the document to make room for comments ([PDF export options](https://help.libreoffice.org/latest/en-US/text/shared/01/ref_pdf_export_general.html)).
They are diagnostic comparisons, not an oracle for complete overflowing comments. The paired
benchmark therefore compares body layout with comments hidden and separately checks every
source word in an actual margin-profile PDF, without claiming native comment-layout parity.

The shared `PaginationEngine` now projects an overflowing column's complete threads into ordinary
flow on appended pages. Paragraph fragments retain paragraph, comment and ancestor-thread source
identities. Reply headers preserve flex layout, and source-only wrappers preserve whitespace.
Appended pages use the last paper dimensions without repeating running stories. They participate
in page limits and NUMPAGES; fitting columns, outside viewer panels and balloon policies retain
their existing behavior. `export-browser.ts` refuses any remaining physical-margin clipping.
The existing converter projects comment bodies to plain text; this fix does not add rich comment
formatting. Long `endnotes`-profile comments have a separate wrapper-fragmentation defect (#1505).

## Signed leading paragraph indents (#1519)

`<w:ind w:left="-540"/>` extends an LTR paragraph 27pt into the leading margin;
`w:start` and RTL paragraphs retain the same signed leading-side arithmetic.
The original Laurel fixtures in the companion fidelity-bench PR use 72pt page margins.

| Input | LibreOffice PDF, LTR origin | Docxodus 15.0.0 | Fixed converter |
| --- | ---: | ---: | ---: |
| −540 twips | 45.1pt | 72pt | 45pt |
| 0 twips | 72.1pt | 72pt | 72pt |
| +540 twips | 99.1pt | 99pt | 99pt |

Word Online was unavailable for this capture; no Word observation is claimed. The small
LibreOffice glyph-origin residual is retained. `CreateStyleFromInd` and the border wrapper
previously clamped the leading offset. Both now preserve its sign, and border grouping compares
the resulting signed geometry. A hanging-only bordered paragraph still has an implicit zero
leading indent: its inner paragraph compensates the wrapper before applying `text-indent`.

## Widow control permits paragraph splitting (#1520)

For a 256pt text band and 16pt exact line spacing, a ten-line prelude followed by
nine lines with `<w:widowControl/>` leaves six target lines on page 1 and three on
page 2 in LibreOffice. The property also works when inherited from a paragraph
style. Before the fix, Docxodus moved all nine lines to page 2.

| Target properties / space left | LibreOffice | Fixed Docxodus |
| --- | --- | --- |
| Widow control, six lines fit | 6 + 3 | 6 + 3 |
| Widow control, eight lines fit | 7 + 2 | 7 + 2 |
| Widow control disabled, eight lines fit | 8 + 1 | 8 + 1 |
| Widow control, only one line fits | 0 + 9 | 0 + 9 |
| Explicit keep-lines, six lines fit | 0 + 9 | 0 + 9 |

These are local LibreOffice observations; Word Online was unavailable. The shared
paginator now checks the two-line minimum on reflowed fragments instead of using
widow control as a whole-paragraph keep. This prevents bordered groups from choosing
a midpoint that reflows into a one-line tail while retaining valid word boundaries
when the source text wraps at hyphens. Inline pictures do not
disable text-line widow control; an oversized picture paragraph can relax an
impossible minimum only after trying a legal split on a fresh page.

### Oversized body paragraphs with keep-next (#1558)

On Letter paper with 72pt margins, a 73-line paragraph with
`<w:keepNext/><w:spacing w:line="320" w:lineRule="exact"/>` cannot fit the
648pt body. Direct, style-inherited, and combined keep-next/keep-lines cases
previously failed export with clipped body content.

| Input | LibreOffice 25.8.7.3 | Fixed Docxodus |
| --- | --- | --- |
| 73 target lines, no opening paragraph | 40 + 33 lines | 40 + 33 lines |
| Eight opening lines, then 73 kept lines | Opening on p1; target 40 + 33 on p2–3 | Same |
| 37 opening lines, then three kept lines and a closing paragraph | Target and closing on p2 | Same |
| Same fitting case without keep-next | Target on p1; closing on p2 | Same |
| 80 kept lines, then a closing paragraph | 40 + 40 lines; closing on p3 | Same |

The [keepNext specification](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.keepnext)
allows an impossible keep chain to start on a new page and break as needed.
Word Online was unavailable; the table records native LibreOffice observations,
not Word parity. In particular, an impossible chain need not keep its final line
and the following paragraph on the same page.

`tryFragmentParagraph` grants keep-next relaxation only after the oversized body
paragraph reaches an empty page, with resolved notes. Continuations retain that
permission and the tail's linkage to the following block. The existing Range
splitter preserves line boundaries, widow constraints and source identities.
An owned CSS `break-after:avoid` can relax with it; forced breaks and unowned
avoid rules remain guarded. Note, table-cell, linked-textbox and grouped
border/comment paragraph policies are outside this repair.

### Exact line spacing and bounded justified spaces (#1524)

The authored sentence “Soft amber lamps guide seven quiet boats toward shore.” has a natural
advance slightly above a 298pt column at 12pt. The minimal paragraph uses
`<w:jc w:val="both"/><w:spacing w:line="300" w:lineRule="exact"/>`; the modern variant adds
`<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>`.

| Renderer / policy | First line | Baseline pitch |
| --- | --- | --- |
| Word for the web, omitted mode (14) | Ends with “toward” | 15pt |
| Word for the web, mode 15 | Ends with “shore.” | 15pt |
| LibreOffice 25.8.7.3, modes 14 / 15 | Matches the corresponding Word line | 15pt |
| Docxodus before #1524, either mode | Ends with “toward” | 15pt |
| Docxodus after #1524 | Matches the mode-specific Word line | 15pt |

Word substituted ArialMT for the original Liberation Sans request. Four separately authored
Arial benchmark captures confirm both modes with justified and left alignment; only modern
justification fits “shore.” on the first line. These are line-choice observations, not font-outline
or raster-parity claims. The original input and native output hashes are retained in
`TestFiles/ExactJustificationFlow/word-observations.json`.

The existing selector in `npm/src/word-text.ts` already applies the bounded-space policy to
automatic spacing. Exact paragraphs had been excluded with other contexts lacking a precision
paint model. They now reuse that selector with per-line HTML space advances, retaining their
exact baseline and full pitch. Tight ink, rich runs and other unsupported flow remain on their
existing path; no document-wide negative spacing is applied.

### Hard page breaks and the following paragraph mark (#1570)

A break-only paragraph and a terminal break should not create an extra line at the top of the
next page when the compatibility flag is absent:

```xml
<w:p><w:r><w:t>First</w:t></w:r></w:p>
<w:p><w:r><w:br w:type="page"/></w:r></w:p>
<w:p><w:r><w:t>Second</w:t></w:r></w:p>
```

The issue author's [Word print results](https://github.com/JSv4/Docxodus/issues/1570#issuecomment-6701330047)
put both mode-15 documents' first lines at 83.28pt on pages 1 and 2. These are reported Word
measurements, not fresh Word captures by this change. With Liberation Serif 12pt, zero paragraph
spacing and the original issue packages, local LibreOffice 25.8.7.3 and public Chromium export give:

| Case | Word page-2 extra line height | LibreOffice | Docxodus before | Docxodus fixed |
| --- | ---: | ---: | ---: | ---: |
| Break-only paragraph, mode 15 | 0pt | 0pt | 25.5pt | 0pt |
| Break at end of text, mode 15 | 0pt | 0pt | 12pt | 0pt |
| Same two cases, mode 12 | Not printed | 0pt | 25.5pt / 12pt | 0pt |
| Explicit `splitPgBreakAndParaMark` | Not printed | 13.8pt | 25.5pt | 13.5pt |

The last row intentionally differs from the issue's original zero-height hypothesis.
[The documented compatibility option](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.splitpagebreakandparagraphmark)
moves a terminal paragraph mark onto a line after the break. Explicit false retains the ordinary
zero-gap behavior. The 0.3pt native/browser line-height difference is the existing automatic-line
metric difference; this change does not tune it. Word validation of that explicit-flag case remains
pending. Authored exact-line-height benchmark cases independently check the flag and its false
control against LibreOffice, alongside no-break, blank-paragraph and ordinary line-break controls.

`ProcessBreak` formerly emitted a block `div` inside `p`, which HTML parsing closes early, adding
an empty paragraph. Break-only source paragraphs also acquired an unformatted NBSP placeholder.
The shared page/column paragraph splitter now emits legal sibling page markers and retains only
source-authored content or the explicitly requested paragraph-mark line. Empty hyperlink/revision
shells and bookmarks cannot add spacing; their targets remain on a surviving paragraph. Splitting
stops at nested textbox/media stories. Inline formatting, source identities, blank lines and
intentional whitespace survive. A leading break keeps a zero-height carrier; repeated run breaks
and a terminal unflagged break follow the independently checked LibreOffice boundary behavior.

A separate source-mapping limitation remains: joining a paragraph through a hidden mark to a
break-only paragraph leaves an unmeasurable nested canonical source. Both the unchanged renderer
and this change reject that export; this fix does not suppress the completeness check or claim
support for that joined-source case.


### Picture-only paragraphs and minimum row margins (#1568)

The issue author's [Word print results](https://github.com/JSv4/Docxodus/issues/1568#issuecomment-6701329842)
confirm a 113.8pt baseline step across a 100pt picture at single spacing, 127.55pt at double
spacing, and a 42pt row pitch for a 30pt minimum with 6pt top and bottom cell margins. These
are reported Word measurements; this change does not include new Word PDFs.

Original Liberation Serif 12pt fixtures, with zero paragraph spacing, give these local results:

| Case | LibreOffice 25.8.7.3 | Public export before |
| --- | ---: | ---: |
| 100pt picture, single spacing | 113.8pt | 117pt |
| 100pt picture, 1.15 spacing | 115.85pt | 117.75pt |
| 100pt picture, double spacing | 127.6pt | 123.75pt |
| 30pt minimum row, no vertical margins | 30pt | 30pt |
| 30pt minimum row, 6pt top margin | 36pt | 30pt |
| 30pt minimum row, 6pt top and bottom margins | 42pt | 30pt |

An 8pt or 20pt paragraph mark does not change the single-spaced picture result. Additional
native controls keep a picture shorter than the natural font line within that minimum line;
a multiple adds its extra font-line height. This is not a rule for lines that contain both
pictures and text. Those lines retain their existing text descent. Exact and minimum line
spacing, explicit breaks, multiple pictures and floating drawings retain their existing path.

Bottom-aligning the sole inline picture removes the otherwise unused text descent. Its bottom
margin under a multiple is the additional natural text-line height, derived from the inherited
line height. Font preparation therefore continues to supply the same unrounded metrics used by
ordinary text, without introducing another font-height estimate.
The inline-media guard recognizes both XHTML and unnamespaced image handlers, so the text-only
baseline lift for automatic multiples cannot move a picture upward into the preceding paragraph.

A minimum table row bounds content before its vertical cell margins and collapsed borders.
Native variants with opposing cell margins (12pt top in one cell, 12pt bottom in another)
advance 54pt: the row uses the largest top and largest bottom separately. The converter records
that resolved margin height so the shared border-layout refresh retains it after fragmentation.
Rows whose content already exceeds the minimum continue to grow to fit. Exact/automatic row
height behavior is a baseline control here, not a new native-parity claim: LibreOffice interprets
some authored exact and automatic rows differently from the existing Word-validated paths.

### Plain OMML equations and native math-font substitution (#1554)

A minimal fraction is `<m:oMath><m:f><m:num><m:r><m:t>27.5</m:t></m:r></m:num>`
`<m:den><m:r><m:t>9</m:t></m:r></m:den></m:f></m:oMath>`. Enclose it in
`m:oMathPara` for display math. The independently authored benchmark sets
`<m:mathPr><m:mathFont m:val="DejaVu Serif"/></m:mathPr>` in settings, with
Liberation Serif body text and 12pt document defaults.

| Renderer | Observed result |
| --- | --- |
| Word Online | Unavailable for this capture; no typography or baseline parity claim |
| LibreOffice 25.8.7.3 | Selectable operands, but ignores the requested math face: Liberation Serif fractions and Liberation Serif/OpenSymbol roots |
| Docxodus before | Whole-equation `[MATH]` placeholder; strict font export also refuses its unresolved generic monospace face |
| Docxodus after | Selectable MathML fractions and roots; configured DejaVu Serif covers operands and radical layout |

LibreOffice's equation outputs are retained but ineligible for font-dependent geometry scoring.
Its root PDF words separate `√` from the radicand, while Chromium extracts `√64` as one word;
the benchmark records the difference without token normalization. Independent MathML structure,
operand order, required-font presence, PDF text and fraction-bar paint checks establish the bounded
projection. An absent OMML math font permits substitution, so the converter uses CSS `math`
rather than silently choosing the body face.

`WmlToHtmlConverter.Math.cs` projects only complete supported expressions. The shared run-style
resolver supplies equation size without the paragraph mark's direct formatting or a larger adjacent
run. Unknown properties and richer styles retain a whole-equation diagnostic. The browser font
inventory checks MathML's actual italic identifier code points and each radical's generated `√`;
the paragraph fragmenter moves complete inline equations, and prose baseline correction skips
MathML just as it skips other independently laid-out media.

### OMML structure defaults that are easy to get wrong (#1705)

These come from ECMA-376 Part 1 §22.1 and from Word-authored files in `TestFiles/`. The Word
renders that check them are in the next section.

- **`m:vertJc` on `m:groupChr` has two different defaults.** An absent element means `top`, but an
  element present without `m:val` means `bot` (§22.1.2.119). Word's overbrace writes
  `<m:chr m:val="⏞"/><m:pos m:val="top"/><m:vertJc m:val="bot"/>`, and an underbrace takes the
  element defaults (`⏟`, `pos` `bot`, `vertJc` absent = `top`). Both keep the operand on the
  baseline, which is the only layout MathML `munder`/`mover` draws. The converter accepts exactly
  those two combinations and keeps the diagnostic for the other two.
- **Word writes formatting that changes nothing on almost every equation.** Each `m:r` carries
  `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>`, and each structure's
  properties end in `m:ctrlPr` with the same fonts, often plus `<w:i/>`. A converter that refuses
  every `w:rPr` never draws a Word equation. Docxodus accepts these when the fonts name the
  document's `m:mathFont`.
- **Some Word files theme the East Asian font slot**: `w:eastAsiaTheme="minorEastAsia"` on the same
  `w:rFonts` (`TestFiles/WC/WC031-Two-Maths-Before.docx`). Word picks one of four font slots per
  character ([MS-OI29500] §2.1.87), and Latin math text never uses the East Asian one, so that
  attribute does not change the drawing. The converter checks only the slots a run's characters
  use, through the slot table `FormattingAssembler.DetermineFontTypeFromCharacter` implements, and
  resolves theme fonts through the theme's font scheme (`*Ascii`/`*HAnsi` to `a:latin`, `*EastAsia`
  to `a:ea`, `*Bidi` to `a:cs`). The same themed font on a CJK character still keeps the diagnostic
  unless it names the math font (#1710).
- **Word writes its math settings into every document it saves**, each at the value the setting has
  when absent; see "Word's default math settings" below (#1710).
- **`m:acc` stores combining marks** (U+0302 by default, U+20D7 for a vector arrow). MathML needs
  the spacing form (U+02C6, U+2192) in its accent `mo`; a combining mark alone has no glyph.

### Word's default math settings (`m:mathPr`) and what each one changes (#1710)

Word 2024 (16.0.20326) adds this block to `word/settings.xml` of every document it saves, including
one that had no `m:mathPr` when it was opened:

```xml
<m:mathPr><m:mathFont m:val="Cambria Math"/><m:brkBin m:val="before"/><m:brkBinSub m:val="--"/>
<m:smallFrac m:val="0"/><m:dispDef/><m:lMargin m:val="0"/><m:rMargin m:val="0"/>
<m:defJc m:val="centerGroup"/><m:wrapIndent m:val="1440"/><m:intLim m:val="subSup"/><m:naryLim m:val="undOvr"/></m:mathPr>
```

The converter used to refuse a document's math whenever `m:mathPr` held anything but the font and
the two limit settings, so every equation of a Word-saved document became `[MATH]`.

Each setting was measured by writing one document per variant (an inline equation, a display equation
with a fraction, a sum and an integral, and a display equation too long for one line), exporting each
to PDF with Word, and comparing the equation regions with the default block's pixel for pixel at 150
dpi. "Same" means zero differing pixels.

| Variant | Inline equation | Display equation that fits | Display equation too long for the line |
| --- | --- | --- | --- |
| no `m:mathPr`; `m:mathFont` only | same | same | same |
| `m:smallFrac` on | same | same (no visible effect on a top-level fraction) | same |
| `m:dispDef` off | same | set at the left margin | set at the left margin, broken differently |
| `m:lMargin` / `m:rMargin` 1440 | same | centred between the narrowed margins (shifts 0.5 in) | narrower lines |
| `m:defJc` `left` / `right` | same | at the left / right margin | first line at that margin |
| `m:defJc` `center` | same | same | each line centred on its own |
| `m:brkBin` `after` / `repeat` | same | same | operator ends the line / is repeated on both lines |
| `m:brkBinSub` `+-` (with `repeat`) | same | same | a repeated minus becomes a plus on the next line |
| `m:wrapIndent` 0 / 2880, `m:wrapRight` | same | same | continuation lines at that indent / flush right |
| `m:intLim` `undOvr`, `m:naryLim` `subSup` | same | limits move (drawn since #1705) | same |

| | Word | LibreOffice | Docxodus |
| --- | --- | --- | --- |
| Default block | draws exactly as with no settings | not checked (not installed on the test machine) | was `[MATH]` for every equation; now draws as with no settings |

What follows for the converter (`MathSettingsDrawn` in `WmlToHtmlConverter.Math.cs`, one table of
setting to accepted values):

- `m:smallFrac` off, `m:dispDef` on, `m:lMargin`/`m:rMargin` 0 and `m:defJc` `centerGroup` are the
  values the MathML output already draws: display math, centred between the text margins. `center`
  is accepted too, because a display paragraph is projected only when it holds one equation, and Word
  draws one equation that fits the same under both. Any other value keeps the placeholder.
  `m:smallFrac` on showed no difference here, but it was only measured on a top-level fraction, so it
  stays refused.
- `m:brkBin`, `m:brkBinSub`, `m:wrapIndent` and `m:wrapRight` change nothing unless Word has to break
  the equation, so every valid value is accepted.
- **Known difference, with or without these settings:** the MathML output never breaks an equation. A
  display equation wider than its line is one line that runs past the right margin (the test
  equation is 2235 px in an 800 px column), where Word breaks it before a binary operator and indents
  the continuation lines 1 inch. Refusing such equations would need the converter to measure them,
  which it cannot do. Inline equations are likewise one unbreakable box.
- Settings Word does not write by default (`m:interSp`, `m:intraSp`, `m:preSp`, `m:postSp`) are not
  modeled and keep the placeholder at any value.

**Word 2024's run defaults had the same effect.** A document created in Word 2024 carries
`<w:kern w:val="2"/>` and `<w14:ligatures w14:val="standardContextual"/>` in `w:rPrDefault`. The
equation's font size is resolved from the paragraph's run properties, and any property other than
fonts, size and language used to keep the placeholder, so a fresh Word 2024 document showed `[MATH]`
even with its settings accepted. Removing both properties from such a document changes no pixel of its
display equation in Word, so they are now passed over; other run formatting (bold, for one) still
keeps the placeholder.

The two corpus documents that carry the block now draw: `TestFiles/HC031-Complicated-Document.docx`
(one binomial sum) and `TestFiles/WC/WC022-Image-Math-Para-Before.docx` (two). Against Word's PDF
they are complete, centred and structurally the same. Two differences in spacing remain from the
projection itself, not from the settings: brackets typed as ordinary characters get operator spacing
(`( x + a )` for Word's `(x+a)`), and a hyphen-minus in a run is drawn as typed where Word draws a
minus sign (`n - k` for `n−k`).

### What Word 2024 draws for those structures, against the MathML in Chromium (#1705)

One hand-written document with 39 inline equations, one per structure and property above, plus two
display equations, was exported to PDF by Word 16.0.20326 and converted to HTML and rendered in
Chromium 143 with Cambria Math. All 41 project (no placeholder). Scripts, pre-scripts, n-ary
operators, delimiters, matrices, functions, accents, limits, braces, boxes, no-bar fractions and the
styled alphabets match Word's drawing. Four did not, and what Word does is the finding:

| OMML | Word 2024 | MathML as first projected | Now |
| --- | --- | --- | --- |
| `m:bar` (top and bottom) over `x+y` | a rule as wide as the operand | `mover`/`munder` with a stretchy `‾` / `_`: one character wide, because Cambria Math has no stretch variants for either | the operand's `mrow` with a `border-top` / `border-bottom` |
| `m:eqArr` rows `x&=1`, `y+z&=22` | rows meet at the `=`: `x` is set right, against it | `mtd` with `text-align: right`: Chromium leaves the cell's math at the left | `text-align: -webkit-right` / `-webkit-left` after the standard declaration |
| `m:m` with `m:mcJc` `left`/`right` | column set to that side | same `text-align`, same result | same fix |
| `m:f` type `lin` | `a/b`, slash tight | `a / b`, infix operator spacing | `lspace="0" rspace="0"` |

Why `text-align` alone does nothing in Chromium: a cell's math is a block-level box, and
`text-align: right` moves only inline content. Chromium's own stylesheet centres cells with
`text-align: -webkit-center`, the keyword that also moves block children, so the matching
`-webkit-right` / `-webkit-left` is what takes effect. An engine that does not know the keyword
drops that declaration and keeps the standard one. Not checked in Firefox or Safari.

Other things the render settled:

- **`m:lit` changes nothing Word draws here.** `<m:r><m:rPr><m:lit/></m:rPr><m:t>a+b</m:t></m:r>`
  is drawn exactly like the same run without it, with ordinary spacing around the `+`. Projecting a
  literal run as an ordinary one is therefore faithful; only its `&` in an equation array keeps
  the diagnostic.
- **Word sets under/over limits beside an inline n-ary operator** (`∑` with `limLoc` `undOvr`
  draws as `∑ᵢⁿ` in a line of text and stacked in a display equation), which is what
  `movablelimits="true"` gives.
- **Known remaining difference, not fixed here.** Word sets `k=0` in a limit or script tight;
  Chromium keeps full operator spacing at script size. (A run that *starts* with an operator after
  an operand, `<m:r>a</m:r><m:r>+c</m:r>`, used to lose the space before it; see the next section.)

Code: `WmlToHtmlConverter.Math.cs` (`MathExpression`, `MathCellAlignment`). Tests:
`A_bar_is_a_rule_as_wide_as_its_operand`, `Matrix_columns_keep_their_justification`,
`Display_equation_arrays_keep_display_style_and_align_rows_at_their_points`,
`A_linear_fraction_slash_is_set_tight`.

### What Word 2024 draws for the rest of OMML: spaces, ordinary text, styles, phantoms, skewed fractions, strikes, lines (#1705)

Two kinds of document, both exported to PDF by Word 16.0.20326 and measured from the PDF's glyph
positions (12 pt Cambria Math): documents written by hand with one equation per variant, and a
document Word built itself through its object model, with its equation gallery and typed equations
made bold, italic or coloured, phantoms, struck border boxes, a skewed fraction, Shift+Enter lines
and "Align at this character". Word wrote `w:eastAsiaTheme="minorEastAsia"` into that document's
run fonts, which still keeps every equation on the placeholder (#1726 handles it), so it was counted
with that attribute removed: on `main` 28 of its 37 equations were placeholders; with this change all
37 draw. The MathML was rendered in Chromium with Cambria Math and compared by
eye.

| OMML | Word 2024 | Docxodus |
| --- | --- | --- |
| spaces in `m:t` (`a b`, `a  b`, `a    b`, no-break space) | each at the font's space width (about 0.22 em), added to any operator spacing; an em space is 1 em | an `mtext` keeping the characters (`white-space: pre`): the font's own widths |
| one space after a comma | absorbed: `a, b` is exactly as wide as `a,b` | drawn, so 0.2 em wider |
| exactly two spaces after a comma, display math | a 2 em gap, which the gallery's Taylor expansion (`+⋯,  −∞<x<∞`) relies on; three or more are drawn at their width, and inline two are | drawn at their width: the Taylor expansion's gap is about 0.5 em where Word's is 2 em |
| `m:nor` | text in the run's font (Cambria Math from the `w:rFonts` Word writes on it; the paragraph's Calibri without them), no math italics, no operator spacing (`speed+2`); `w:b`/`w:i` make it bold or italic; an `m:sty` on it changes nothing | one `mtext` in the run's weight, slope and colour; without `w:rFonts` it keeps the placeholder |
| `m:sty` `b`/`bi` | letters and digits bold; `+ = , ( ) ∞` plain; `∂ ∇` bold | the same |
| `w:b`, `w:i` on a math run | change nothing | change nothing |
| letters with no form in the run's alphabet | Cyrillic plain in every style; script, fraktur and sans-serif Greek plain; Hebrew bold under `b`/`bi` | placeholder, as before |
| `m:phant` | shown unless `m:show` is off; `zeroWid` draws the operand from its start over what follows (`x` over the next `+`); `zeroAsc`/`zeroDesc` let it overflow a radical around it; a shown phantom of `+` between `a` and `b` is set tight, like an ordinary atom; `m:transp` changed nothing in four cases | `mphantom` and `mpadded`; a phantom made of one operator has the operator's spacing removed |
| `m:f` `skw` | operands full size beside U+2044, the numerator raised about 0.33 em and the denominator lowered until its top is about 0.25 em above the baseline (0.44 em for `b`, 0.41 em for `2`, 0.21 em for `y`); the slash overlaps each operand by about 0.07 em and grows around a stacked fraction | fixed offsets of 0.33 em and −0.42 em, slash at its own size: an x-height denominator sits 0.2 em lower than Word's, the fraction is about 0.15 em wider, and a tall operand gets a smaller slash. MathML Core has no bevelled fraction, and Chromium clamps a negative `lspace` |
| `m:borderBox` `strikeH`/`strikeV`/`strikeBLTR`/`strikeTLBR` | a line through the box's middle, or from corner to corner | one `linear-gradient` background layer each, with `print-color-adjust: exact` so printing keeps it |
| `m:brk`, with or without `m:alnAt` | ignored while the equation fits its line; in a longer one the line breaks there and the rest wraps | drawn as one line (the projection never breaks an equation) |
| `w:br` in a run, as Shift+Enter writes it | starts a new line; several `m:oMath` without one run on as one line | the same, as `mtable` rows |
| `m:aln` under `m:defJc` `centerGroup` | the lines sit at the first line's left edge; a line with a point moves so the point lines up with the first such line's; one point changes nothing | every line or one line with a point: aligned columns or one left-aligned column; points on only some lines: placeholder |
| `m:aln` under `m:defJc` `center` | each line centred on its own; points change nothing | one centred column |
| `w:color` in a structure's `m:ctrlPr` | paints only the structure's own glyphs (fraction bar, radical, fences, ∑, accent, border); the operands keep theirs | CSS `color` on the structure; since MathML operands inherit it, drawn only when every run inside carries a colour of its own |
| an operator starting a run after an operand (`x²` then `+1`) | binary: `x² + 1` | the run joins its argument's row, so MathML reads the operator as binary; before, first in the run's own `mrow`, it was a tight prefix (`x²+1`). An explicit `form="infix"` would give `!` or a typed `)` default spacing in Chromium |

Line breaks are why `m:oMathPara` can hold several `m:oMath`: Word writes Shift+Enter as
`<m:r><w:rPr>…</w:rPr><w:br/></m:r>` closing one `m:oMath` and starts the next, and "Align at this
character" as `<m:rPr><m:aln/></m:rPr>` on the run that begins with the chosen operator. The
object model's `OMathBreaks.Add` writes `<m:rPr><m:brk/></m:rPr>` on the run starting at the operator,
which, as the table says, Word then ignores while the equation fits.

Not modelled, and recorded here: Word's comma-and-space rule above, the skewed fraction's
content-dependent offsets and growing slash, and lines where only some carry an alignment point.

Code: `WmlToHtmlConverter.Math.cs` (`MathRunTokens`, `MathLines`, `MathAddRows`, `MathExpression`).
Tests: `HtmlMathTests` (`A_display_equation_with_a_run_of_spaces_draws_through_the_public_converter`,
`Ordinary_text_is_one_text_token_in_its_own_weight_and_slope`,
`Math_run_styles_change_letters_and_digits_and_leave_operators_plain`,
`Display_lines_are_table_rows_lined_up_at_their_alignment_points`, `A_manual_break_changes_nothing_on_one_line`,
`A_structure_is_drawn_in_its_control_colour_when_its_operands_carry_their_own`,
`An_operator_that_starts_a_run_after_an_operand_is_not_first_in_its_row` and the phantom, skewed-fraction and
strike tests).

### Bounds on equation input (#1705)

An equation is attacker-controlled input, and two shapes turned a small one into a large amount
of work:

- **Equation-array width.** Every row of an `m:eqArr` is padded to the widest row. One row of
  10,000 `&` and 2,000 one-cell rows (about 120 KB of XML) would have produced 20 million cells.
  A row may now hold at most 64 aligned cells, the same bound a matrix column group's `m:count`
  has; a wider array keeps the placeholder.
- **Plain-text identifiers.** Adjacent upright letters (`m:sty` `p`) form one `mi`. Appending to it
  one letter at a time copied the whole identifier per letter; a 400,000-letter run (a few
  kilobytes zipped) did not finish in twenty minutes. The identifier is now built once and the
  same run converts in about three seconds.

A styled digit outside 0-9 (bold `٣`) keeps the placeholder, since the styled alphabets have only
ASCII digits and it would be drawn unstyled. A run colour must be exactly six hex digits.

## Resizing text boxes beyond an explicit page offset

A direct main-body WPS box on 612 × 792pt paper can author a horizontal page offset
of 650pt or a vertical page offset of 820pt. `wp:positionH` and `wp:positionV` both
contain `wp:posOffset`; the box uses `wp:wrapNone`, no rotation and zero text insets.
The independent Fir reproducer varies only fitting and placement:

```xml
<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:spAutoFit/></wps:bodyPr>
<!-- Or an implicit fixed bodyPr with page-relative width: -->
<wp14:sizeRelH relativeFrom="page"><wp14:pctWidth>20000</wp14:pctWidth></wp14:sizeRelH>
```

| Renderer | Off-paper box | On-paper control |
| --- | --- | --- |
| LibreOffice 25.8.7.3 | All three box labels remain unpainted | All three labels paint |
| Docxodus before this fix | PageMap refuses the missing source fragments | Delivers all labels |
| Docxodus after this fix | Delivers with one authored-clipping warning per hidden paragraph | Delivers all labels |
| Word | Unavailable for this investigation | No new Word parity claim |

`ProcessTextBox` now distinguishes this page-offset provenance from fixed internal
clipping. The paginator resolves page-percentage dimensions before capturing pristine
text geometry, then requires both the authored off-paper offset and the matching final
origin. Existing identity, mutation and partial-ink checks still apply. The grouped-box
reproducer remains separate: LibreOffice relocates its remote member into visible group
bounds, so its child offset is not a sufficient native clipping oracle. Running stories
and unsupported anchor/transform contexts retain their prior verification behavior.

## Group members beyond the paper (#1558)

The original reproducer places a 4-inch group at the left margin of 612pt paper,
with matching `a:ext` and `a:chExt`, zero `a:chOff`, and a fixed member at
`a:off x="9144000"` (720pt). Literal child mapping puts that member at 792pt.
[Office's group-transform notes](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/9ce071a0-4053-4714-9025-1951253cab2a)
define scaling by the ratio of group extents to child extents.

| Renderer | Remote member |
| --- | --- |
| LibreOffice 25.8.7.3 | Repositions it near 403pt and wraps the label into narrow lines |
| Docxodus before this fix | Uses the literal group map, then refuses the unmapped paragraph |
| Docxodus after this fix | Preserves the same map and emits a source-clipping warning |
| Word | No new capture; normalization and visual parity remain unverified |

`sourceTextBoxAnchor` separates the fixed child's clip from the group's placement.
Proof requires unchanged member geometry, an explicit correctly placed root origin and
the original paragraph host where applicable. Empty lines use their own measured rectangles;
their omission needs the same proof but emits no text-loss warning. Partial, transformed,
linked or resized placement remains guarded. LibreOffice is a diagnostic for this case,
not an oracle for excluding source text.

## Single-spaced body text on a line grid (#1551)

The issue author's [Word print measurements](https://github.com/JSv4/Docxodus/issues/1551#issuecomment-6701327908)
declare `<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>`
in `w:docDefaults/w:pPrDefault`, with 12pt text, Letter paper and one-inch margins.
The section carries `<w:docGrid w:type="lines" w:linePitch="360"/>`; the smaller
grid uses `w:linePitch="240"`. There are 120 ordinary one-line paragraphs.

| Case | Word step / first-page lines / pages | Docxodus before |
| --- | --- | --- |
| 18pt grid, explicit single spacing | 18pt / 36 / 4 | 13.799pt / 46 / 3 |
| 12pt grid, explicit single spacing | 24pt / 27 / 5 | 13.799pt / 46 / 3 |
| No grid or paragraph snap disabled | Same layout in the author's Word controls | Identical natural-height layouts |

Single spacing reserves `ceil(naturalHeight / gridPitch)` whole grid slots. Original
section ownership is recorded before conversion rewrites and on block clones; synthesized
shell sections cannot supply a different grid. Effective paragraph snap overrides are read
after formatting assembly. The shared natural-height pass applies the grid only when the
paragraph strut and its direct plain text spans have uniform font metrics. It retains natural
font height separately from grid allocation, including through text fitting and page splits.

Baseline placement retains the existing natural-line policy on editor, viewer and export paths;
the Word measurements above do not establish first-baseline parity. No new Word capture is
claimed. Multiple, exact and at-least spacing, mixed/raised/nested inline content, cells, running
stories, textboxes, revision-bearing documents and other grid types retain their previous
behavior. Word's multiple-spacing formula, cell compatibility option and `beforeLines`/`afterLines`
still require separate measurements; this is a partial resolution of #1551.

### Word 2024 measurements: spacing rules, grid types and cells on a line grid

Measured from Word 2024's own layout (`Range.Information` page and vertical position of each
paragraph) on 120 one-line paragraphs of 12pt Times New Roman, Letter, one-inch margins, with
`w:before="0" w:after="0"` declared in `w:pPrDefault`. The natural line is 13.8pt. Columns are
line step / lines on page 1 / pages.

| Case | Word | Docxodus before |
| --- | --- | --- |
| `auto` 1.15 (`w:line="276"`), 18pt grid | 20.7pt / 31 / 4 | 15.87pt / 40 / 3 |
| `auto` 1.15, 14pt grid; 1.08, 20pt grid | 16.1pt / 40 / 3; 21.6pt / 30 / 4 | not measured |
| `auto` 1.5, 18pt / 15pt / 12pt grid | 27pt / 24 / 5; 22.5pt / 28 / 5; 24pt / 27 / 5 | 20.7pt / 31 / 4 (18pt, 12pt) |
| `auto` double, 18pt / 12pt grid; triple and 2.5, 12pt grid | 36pt; 24pt / 27 / 5; 36pt; 30pt | 27.6pt / 23 / 6 (12pt) |
| `auto` 0.8, 18pt grid | 18pt / 36 / 4 | 11.04pt / 58 / 3 |
| 24pt text: single or 1.5 on 18pt grid, double on 12pt grid | 36pt / 18 / 7 | 36pt (single) |
| `linesAndChars` or `snapToChars`, 18pt, single | 18pt / 36 / 4 | 13.8pt / 46 / 3 |
| `w:docGrid` without `w:type`, or `w:type="default"` | 13.8pt / 46 / 3 | same |
| `exact` 15pt or 24pt, 18pt grid | 15pt; 24pt (grid ignored) | same |
| `atLeast` 15pt / 20pt / 30pt, 18pt grid | 18pt / 36 / 4; 20pt; 30pt | 15pt / 43 / 3; 20pt; 30pt |
| 24pt text, `atLeast` 30pt, 18pt grid | 36pt | 30pt |
| 6pt after or before, 18pt grid; 12pt after; 6pt after on 12pt grid; 1.5 + 6pt after | 24pt; 30pt; 30pt; 33pt | same |
| Table cells, 18pt grid, single or 1.5, with or without `w:doNotSnapToGridInCell` | 13.8pt; 20.7pt (no snap) | same |
| 1.5 + 6pt after, 18pt grid: lines on page 1 | 20 (19 × 33pt + 27pt slot overruns; its text fits) | 19 |
| `w:beforeLines="100"`, 18pt / 12pt grid; with `w:before="60"` | 18pt / 12pt before; 18pt (lines win) | ignored |
| `w:beforeLines="100"` in a table cell, or with `w:snapToGrid w:val="0"`, 18pt grid | 18pt before | ignored |
| `w:beforeLines="0"` with `w:before="120"`; style `beforeLines="100"` under direct `w:before="0"` | 6pt; 18pt | 6pt; 0pt |
| `w:afterLines="50"`, 18pt grid; 15pt `linesAndChars` grid | 9pt; 7.5pt after | ignored |
| `w:beforeLines="100"`, no grid, a grid with no type, or 24pt text without a grid | 12pt before | ignored |

So, in compatibility mode 15:

- Every grid type except `default` (and an absent `w:type`) puts lines on the pitch.
- An `auto` line is `pitch × max(ceil(natural / pitch), multiple)`: the multiple scales the
  pitch, not the natural height, and never shrinks a line below the slots its text needs.
- An `atLeast` line is `max(ceil(natural / pitch) × pitch, value)`; an `exact` line ignores the grid.
- Paragraph spacing is added unsnapped, so the following lines leave the page's grid positions.
- Table cell text never snaps, whatever `w:doNotSnapToGridInCell` says.
- Word centres the text in a grid line: the reported line top moves down by about
  `(height − natural) / 2` (2pt at 18pt, 6.5pt for 1.5 lines at 18pt). A page's last line needs
  only that text, so the lower half of its extra height may pass the bottom margin.
- A line in `w:beforeLines`/`w:afterLines` is the grid pitch, also in cells and unsnapped
  paragraphs, or 12pt without a snapping grid whatever the font. A positive count replaces
  `w:before`/`w:after`, even one set directly over a style's count; a zero count does not.

Docxodus applies the `auto` rule, the three grid types and the line-count spacing in
`Docxodus/Internal/ParagraphLineGrid.cs` (which paragraphs snap, to which pitch, and how long a
spacing line is) and `applyParagraphLineGrids` in `npm/src/line-metrics.ts` (the height), so the
HTML line box, the paginator and the PDF share one value; `lastLineTrailingLeadingPt` in
`npm/src/pagination.ts` admits the half-slot overrun. Tested by `HtmlLineGridTests` and
`npm/tests/pagination-line-grid.spec.ts`. The `atLeast` rule, headers, footers and documents with
tracked changes are covered in "Line grids: at-least lines, running stories and tracked changes"
below.

## Unrelated content changed paragraph fitting and kerning (#1550, #1562)

With 12pt Liberation Serif, a 468pt column, explicit single spacing and compatibility mode 15,
the same ordinary paragraph changed line breaks when a later paragraph contained bold text,
a table, a list or a link. The export's `plainDocument` gate disabled both bounded space
compression and resolved kerning for the whole document.

| Reproducer | Plain document | Before, with unrelated rich content | After, either context |
| --- | --- | --- | --- |
| Justified harbor paragraph (#1550) | First line ends `pier as` | Ends `northern pier` | Ends `pier as` |
| Left-aligned kerning paragraph, no `w:kern` (#1562) | Ends `Where` | Ends `Where Water` | Ends `Where` |
| Same 12pt text with `w:kern w:val="28"` | Kerning disabled by the existing threshold policy | Ends `Where Water` | Ends `Where` |
| Kerning enabled at 8pt in a run, defaults or style | Ends `Where Water` | Ends `Where Water` | Ends `Where Water` |

The [issue author's Word print](https://github.com/JSv4/Docxodus/issues/1562#issuecomment-6701328347)
confirms the unkerned `Where` break beside unrelated bold content. Existing Word observations
already establish the bounded ordinary-space policy; this change does not extend its limits.
Public DOCX regressions cover all five neighboring-content variants and both kerning thresholds
in run, default and style properties. LibreOffice agrees on the absent/enabled kerning distinction,
but applies kerning above the font-size threshold too; those native controls cannot adjudicate it.

`prepareWordText` now admits each paragraph using its own line policy, plain-run checks and
source owner. It retains the graphics/frame and picture-flow guards because spatial exclusions
can affect adjacent paragraphs. Notes, margin comments, table/list content and textboxes retain
their own layout paths; running-story paragraphs and eligible LTR text beside RTL content keep
their existing eligibility. Resolved automatic and exact paragraphs no longer disqualify one
another; each retains its own fitting, pitch and paint policy.

This is a partial resolution. Mixed runs within the affected paragraph, implicit line spacing,
other rendering paths, `wpJustification` condensation limits and default ligatures remain outside
this change. No new Word capture or broader font-shaping parity is claimed.

## Text goes around a floating object on every side that leaves room, also in earlier paragraphs

A picture, shape or text box in `wp:anchor` with a wrap element keeps text off an area: its box (`wp:wrapSquare`), its
outline (`wp:wrapTight`, `wp:wrapThrough`) or the whole width of the column (`wp:wrapTopAndBottom`), each grown by its
distances from text, an outline by those at its sides only. The area is on the page, not in the paragraph that holds the anchor. Text of any paragraph, before
or after it, goes around it, and on both sides when both have room.

```xml
<w:p><w:r><w:t>A long first paragraph …</w:t></w:r></w:p>
<w:p>
  <w:r><w:drawing><wp:anchor distT="63500" distB="63500" distL="114300" distR="114300" simplePos="0" relativeHeight="1"
      behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>
    <wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH>
    <wp:positionV relativeFrom="page"><wp:posOffset>1524000</wp:posOffset></wp:positionV>
    <wp:extent cx="1524000" cy="762000"/><wp:wrapSquare wrapText="bothSides"/>
    <!-- docPr and an ordinary picture graphic follow -->
  </wp:anchor></w:drawing></w:r>
  <w:r><w:t>Last</w:t></w:r>
</w:p>
```

Docxodus drew such an object as a CSS float in its own paragraph. A float narrows only the lines after it, always rests on
a column edge, and leaves one side for text. Where the text of the first lines stands, in points from the paper's left
side, for a 120 x 60pt object with 9pt of clearance at its sides and 5pt above and below, on Letter paper with one inch
margins and lines of exactly 20pt (LibreOffice 24.2):

| Case | LibreOffice | Docxodus before | Docxodus after |
|---|---|---|---|
| Picture in the middle of the column | 72-216 and 375-519 | 192-512, under the picture | 72-216 and 375-519 |
| The same as a shape | 72-216 and 375-519 | all text below the shape | 72-216 and 375-519 |
| The same as a text box | 72-216 and 375-519 | 72-538, behind the box | 72-216 and 375-519 |
| Picture placed from the page, anchored after the text it lies on (above) | 201-521 | 72-538, under the picture | 201-521 |
| Picture mostly in the left margin, which reaches 7pt into the text with its clearance | from 88 | from 160 | from 79 |
| Top and bottom wrapping, 25pt down its paragraph | one line above it, then below it | one line beside it, then below it | one line above it, then below it |
| Picture at the left edge, paragraph with a 36pt left and 18pt hanging indent | 219, then 237 | 201, then 219 | 219, then 237 |

In desktop Word 2024 a picture placed 1,500,000 EMU from the column stands at 190.1pt with text on both sides (#1736,
below). Docxodus put it at 81pt with text on one side, and now does as Word does.

The rules:

- Objects placed from the page or its margins get their place first. One placed from its paragraph or line gets its place
  before it moves that paragraph's own text.
- Where an object takes the place of the column's left edge, indents count from the object.
- Space beside the box of a square object that is less than an inch wide stays empty. Published guides to Word give that
  minimum; it was not measured in Word. LibreOffice fills narrower space.
- Beside an outline there is no such minimum: a line starts in the gap if its next word fits. An outline counts along the
  height of the text itself, not of the whole line, and the distance at the side is added to its widest point there. Both
  are measured in Word: for a 108pt diamond at the column's left edge, Word sets one word left of it on two of its seven
  lines and starts the first line at 145.8pt. The export sets plain paragraphs beside one outline this way
  (`contourRows`); other text takes the outline along the whole line.
- `wrapText="left"`, `"right"` and `"largest"` keep the text on that side.
- Tab stops count from the column's edge, not from the object: for the picture above with a left stop at 216pt, the line
  starts at 201pt and the text after its tab at 288pt, as in LibreOffice.
- A table that does not fit beside an object starts below it.
- An object placed from its text stays on the paper, and may reach into the page's margins. A picture larger than the
  paper is drawn at the size that fits.
- An object that would leave a page without room for one line, such as a full-page picture, lies on the text.

Differences from LibreOffice: it leaves one line empty at the right of an object where the object's area ends inside that
line; it adds the clearance when it aligns an object to a page edge; it moves overlapping objects apart although
`allowOverlap="1"` permits the overlap; and it puts a narrow table below an object it would fit beside.

A line with a tab goes below an object that has room for text on both sides. LibreOffice sets it in both parts.

In the editor's page view, text stands only on the wider side of an object, so that it can flow while it is typed.

Not covered, and drawn as before: objects in headers, footers, notes, table cells, text boxes and sections with more than
one column, and the continuous (unpaged) view. `allowOverlap="0"` is not read.

- Code: `npm/src/wrapped-drawings.ts`, `prepareFlow` and `layoutFrameParagraph` in `npm/src/pagination.ts`, and
  `AddTextExclusionMetadata` in `Docxodus/WmlToHtmlConverter.cs`, which states each object's area.
- Tests: `npm/tests/pagination-wrapped-drawings.spec.ts`, `export-wrapped-drawings.spec.ts`,
  `Docxodus.Tests/RenderingFidelityImageWrapTests.cs`.

## Floating pictures inside a paragraph spanning pages (#1558)

A body paragraph containing a small floating picture can be taller than the page.
The earlier Range gate treated a non-leading anchor or any edge float as indivisible,
so export refused the whole paragraph as clipped. The picture itself need not be tall.
The minimal case has 82 hard-broken lines, 11pt Liberation Sans, exact 16pt spacing,
Letter paper and 72pt margins. Its 72pt picture uses this anchor, inserted after a
chosen number of lines:

```xml
<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0"
           relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
  <wp:simplePos x="0" y="0"/>
  <wp:positionH relativeFrom="column"><wp:posOffset>3810000</wp:posOffset></wp:positionH>
  <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
  <wp:extent cx="914400" cy="914400"/><wp:wrapNone/>
  <!-- docPr and an ordinary picture graphic follow -->
</wp:anchor>
```

| Case | LibreOffice 25.8.7.3 | Docxodus after this fix |
| --- | --- | --- |
| Nonwrapping anchor after 0, 1 or 39 lines | Picture on page 1 | Same source-fragment ownership |
| Nonwrapping anchor after 40 or 41 lines | Picture on page 2 | Same source-fragment ownership |
| Nonwrapping anchor after all 82 lines | Picture on page 3 | Same source-fragment ownership |
| Leading square/tight picture, zero horizontal offset | Picture at left margin; text on three pages | Same; 40/40/2 labeled lines |
| Leading square/tight picture after a separate 38-line prefix | Picture stays on page 1 and overhangs the body bottom | Same (at first the picture's part of the paragraph moved to page 2) |
| Word | No new capture available | No Word parity claim |

`PaginationEngine.fragmentDrawingBoxes` admits fixed-base nonwrapping anchors at any
source position in body paragraphs. Range cloning retains each drawing with its source;
moving every anchor to the paragraph head would put later pictures on the wrong page.
Cells, notes and textboxes retain their narrower admission rules. Wrapping pictures, late ones
included, are now placed on the page before its text is laid out (previous section). Minimum-height-row
clipping is not resolved by this change.

## A picture placed from its paragraph's top sits below the top of its page fragment (#1736)

A square-wrapped picture placed by a vertical offset from its paragraph prints that far below the
top of the paragraph, however its horizontal position is given, and the lines above it are not
wrapped. When the paragraph runs over several pages, Word measures the offset from the top of the
part of the paragraph that holds the picture's run, not from the top of the whole paragraph.

```xml
<w:p>
  <w:r><w:t xml:space="preserve">Item 1 … Item 3 of the field log … </w:t></w:r>
  <w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" …>
    <wp:simplePos x="0" y="0"/>
    <wp:positionH relativeFrom="column"><wp:posOffset>3800000</wp:posOffset></wp:positionH>
    <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
    <wp:extent cx="1828800" cy="1280160"/><wp:wrapSquare wrapText="bothSides"/>
    <!-- docPr and an ordinary picture graphic follow -->
  </wp:anchor></w:drawing></w:r>
  <w:r><w:t xml:space="preserve">Item 4 … Item 120 of the field log …</w:t></w:r>
</w:p>
```

Measured in desktop Word 2024 (16.0.20326, Windows 11) by saving PDF through `SaveAs2`: A4 with 1 in
margins, a styles part setting Times New Roman 12 pt so both renderers use metric-compatible faces,
and a 2 × 1.4 in picture. x is the picture's left edge on the page, top its top edge.

| Placement | Word 2024 | Docxodus before | Docxodus after |
| --- | --- | --- | --- |
| `posOffset` 3,800,000 from the column (above) | 3 pages; x 371.2, top 96 (the paragraph's top) on page 1 | export fails: page 2 body content clipped | 3 pages, the same page breaks; x 370.5, top 96 on page 1 |
| `wp:align right` (control) | 3 pages; x 379.3, top 96 on page 1 | 3 pages, the same page breaks; x 379.5, top 96 | unchanged |
| the same offset from the margin | as from the column | export fails | as from the column |
| `posOffset` 1,500,000, text on both sides | x 190.1, text left and right of it | export fails | 3 pages; x 81, top 96, text on its right only (since then x 190, text on both sides) |
| the first placement, anchored before "Item 100" | top 72 on page 3, the top of that page's part of the paragraph | export fails | top 72 on page 3; page 1 ends one line short (below) |
| the first placement 254,000 lower (`positionV` offset 20 pt) | top 116 on page 1; the line above it unwrapped | export fails | 3 pages, the same page breaks; top 116, the line above it unwrapped |
| 1,270,000 lower (100 pt) | top 196 | export fails | top 196 |
| 254,000 lower, anchored before "Item 100" | top 92 on page 3 (72 + 20) | export fails | top 92 on page 3 |

**Analysis.** The converter renders a square, tight or through picture as a CSS float, which
always rests against a column edge: an aligned picture flush with it, an offset one behind its
clearance margin on the far side (`distR` here, 9 pt), which is where the reference puts it to
within about 1 pt here (the 8 pt gap the offset leaves, against 9 pt of clearance). It marked the float `data-docx-edge-picture` only
when it was aligned to a column edge, or at a zero left offset, and at a zero vertical offset.
The paginator may split a paragraph only around a marked float: it keeps the picture at the top of
whichever fragment holds its run and rebuilds the wrapping exclusion there, which is the
placement measured above. That needs only the vertical anchor; the paginator copies the float's
side, margins and `shape-outside` as the converter wrote them, so a vertical offset can travel in
the float's top margin.

**Fix.** `ApplyAnchorTextWrap` marks every wrapping float placed from its paragraph's top, at a
vertical offset of zero or more, whatever its horizontal placement. A positive offset is added to
the float's top margin; for a rectangular wrap, `shape-outside: inset(<offset> 0 0 0) margin-box`
keeps that margin from excluding the text above the picture (a contour is drawn from the border box
already). The horizontal approximation is unchanged here: a picture with text on both sides in Word still
has text on one side only.

**Since then** pictures in the body's text no longer use this float on pages: see "Text goes around a floating object on
every side that leaves room" above. The float remains in table cells, notes, running stories and continuous HTML.

**Not changed.** A picture placed above its paragraph's top (a negative offset), or vertically relative
to the page, margin or a line, is not marked, so a paragraph longer than a page holding one still fails
to export. The top clearance `distT` still lowers the picture as well (zero in the measurements above). When the picture's run lies past the paragraph's first page, the paginator chooses
the earlier pages' break points from a layout with the picture's exclusion at the paragraph's top,
so the last line before the first break can end a few words short ("Item 42 … the north" here,
where Word fills the line). An aligned picture does the same on `main`.

**Code and tests.** `Docxodus/WmlToHtmlConverter.cs` (`ApplyAnchorTextWrap`);
`RenderingFidelityImageWrapTests` (`OffsetPictureAtItsParagraphTopKeepsItsFloatFallbackAsAnEdgePicture`,
`PictureBelowItsParagraphTopCarriesItsOffsetAsAnEdgePicture`,
`PictureAboveItsParagraphOrPlacedOnThePageIsNotAnEdgePicture`); `export-floating-paragraph.spec.ts`
(column-offset picture on page 1, lowered on page 1 and on page 2, with a right-aligned control).

## Empty runs enlarged every line of a nonempty paragraph (#1565)

An empty text run with a larger size was selected by `DefineStrutFont`, raising the base height
used by every line and automatic spacing multiple. With 12pt Liberation Serif and double
spacing, prepend `<w:r><w:rPr><w:sz w:val="28"/></w:rPr><w:t/></w:r>` to an ordinary paragraph
whose spacing is `<w:spacing w:line="480" w:lineRule="auto"/>`.

| Case | Word | Retained LibreOffice print | Docxodus before |
| --- | --- | --- | --- |
| Ordinary 12pt double-spaced text | Expected control: 27.6pt | 27.6pt | 27.59–27.60pt |
| Same text with an empty 14pt run | 27.5–27.77pt | 27.6pt | 32.19–32.20pt |

The Word result is the [issue author's existing measurement](https://github.com/JSv4/Docxodus/issues/1565#issuecomment-6701329112),
not a new capture. Current-main public export reproduces the inflated pitch with identical text
and line breaks. The converter now skips runs containing only properties and empty text when
choosing the strut of a nonempty paragraph. The existing empty-paragraph marker preserves blank
paragraph behavior; whitespace and structural content remain eligible. This does not implement
mixed-font line metrics, minimum-line baselines or blank-break policies.

## A smaller line minimum compressed uniform larger text (#1566)

With 20pt Liberation Serif, `<w:spacing w:line="320" w:lineRule="atLeast"/>`
declares a 16pt minimum below the font's approximately 23pt natural line. The converter
instead emitted a fixed 16pt line, causing visible overlap. The issue author's existing
[Word print measurements](https://github.com/JSv4/Docxodus/issues/1566#issuecomment-6701329387)
confirm a 23pt pitch. Current-main public export measured 15.94pt on the reproducer,
against 23.00pt on its single-spacing control; individual PDF origins round to 0.75pt.

The converter retains the authored minimum as `--docx-min-line-height`. The shared
natural-metrics pass restores a uniform ordinary paragraph's natural height in the body,
table cells, numbered paragraphs, running headers/footers and plain note paragraphs when
its current fixed height matches that smaller minimum. Its runs retain their font and
source text, and the existing natural-line baseline correction applies in read-only output.
Uniform list numbers and tab wrappers receive the same natural height. Flat numbers without
a suffix keep their ordinary inline path. The same pass owns viewer and editor layout before pagination.

Endnotes carry a note-identity span inside each paragraph and an outer list presentation.
The recovery admits that exact structure, updates the uniform wrapper and its leaf runs,
and preserves both paragraph and note identities through page continuations. A same-paragraph
raised or linked note reference remains outside the uniform-text contract. The original
header/footer/footnote/endnote minimum/control packages have identical LibreOffice line
positions at 23pt; before recovery, export compressed the lines to 16pt and rejected the
minimum-spaced footnote as clipped. No new Word capture is claimed.

Independent narrow running-story controls exposed one more difference: recovered minimum
text remained in the HTML paint path while its natural control used fitted vector text.
The repeated digits in `Poppy011` were 0.742pt narrower under browser kerning. After successful
uniform-height recovery, the paragraph now carries the equivalent single-spacing marker,
allowing the existing text fitter and painter to handle both forms identically. The authored
minimum remains intact, and excluded mixed or above-natural paragraphs receive no marker.
Public body/header/footer regressions compare every glyph bound and PageMap rectangle.

This is a partial resolution. Mixed fonts, raised text, explicit breaks, pictures, blank
paragraphs, differently styled markers and frames retain their existing metrics. The original
below-natural recovery did not address the confirmed 13pt minimum on 10pt text; the subsequent
small-minimum correction is documented below. No new Word capture is claimed.

## A larger space-only run raised ordinary text lines (#1565)

With 10pt text under a 12pt default, a separate `<w:r><w:t xml:space="preserve"> </w:t></w:r>`
selected the larger paragraph strut and contributed its own inline font metrics. The
[issue author's Word print](https://github.com/JSv4/Docxodus/issues/1565#issuecomment-6701329112)
records 11.5pt on every line of `default-size-space-run.docx`; the retained LibreOffice print
advances 11.55pt, while the earlier Docxodus reproduction advanced 13.5/14.25/13.5pt.
This uses the existing Word measurement, not a new capture.

The shared converter now excludes ordinary U+0020-only runs from the strut when their own
paragraph has visible text and automatic spacing. The space retains its font, text and width,
with a zero-height top-aligned inline box. Zero height alone is insufficient: a much larger
space can still contribute ascent relative to the baseline. Tests compare first baseline and
paragraph height with unchanged controls at 12, 48 and 100pt, as well as line pitch, complete
text, source anchors and horizontal advance across continuation pages.

Blank and space-only paragraphs, tabs, explicit breaks, NBSP, painted or raised spaces,
other line rules and nested runs retain their existing metrics. The visibility check stays
within the host paragraph, excludes hidden text and conservatively excludes web-hidden text
in both views. It is cached once per source paragraph to avoid quadratic scans. Mixed visible
fonts and blank-break baseline policy remain outside this partial resolution.

## A line's height comes from the text on it: breaks, list numbers, alignment (#1565)

Desktop Word 2024 printed every fixture attached to #1565, plus variants, in Times New Roman,
Arial and Courier New (the metric twins of the Liberation fonts in the issue's generators).
Word puts baselines on a 0.12pt (1/600in) grid; steps are baseline to baseline, in points.
Docxodus figures are public PDF exports, whose glyph origins round to 0.75pt. Two of the
reproducers, under a 12pt Times New Roman default with `<w:spacing w:line="240" w:lineRule="auto"/>`:

```xml
<w:p><w:r><w:t>First line at twelve points.</w:t></w:r>
  <w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:br/></w:r><w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:br/></w:r>
  <w:r><w:t>Third line after an empty line.</w:t></w:r></w:p>
<!-- numbering.xml: the level's number is 18pt over 12pt item text -->
<w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:rPr><w:sz w:val="36"/></w:rPr></w:lvl>
```

| Fixture | Word | Docxodus before | Docxodus after |
| --- | --- | --- | --- |
| 16pt word opening 9pt text | 11.88 out of the tall line, then 10.32–10.44 | 12.07, then 10.50/9.75 | Unchanged |
| The same, centered or justified | 11.88, then 10.32–10.44 | 18.00–18.75 on every line | 12.07, then 10.50/9.75 |
| 16pt word ending 9pt text | 16.92 into the tall line, 11.88 out | 16.50, 12.08 | Unchanged |
| 16pt lead word, 1.15 multiple | 14.64, then 11.88–12.00 | 14.31, then 12.00 | Unchanged |
| Two 8pt breaks between 12pt lines | 23.04 across the empty line | 27.75 | 23.25 |
| Two 20pt breaks, then a 20pt break ending a text line | 36.84, then 13.80 | 45.75, then 23.25 | 36.75, then 13.50 |
| Two 8pt breaks, 1.15 multiple | 26.40, then 15.96 | 33.00, then 17.25 | 26.25, then 15.75 |
| 9pt text after breaks, 16pt lead word | 11.88, then 10.44 | 18.00, then 18.75 | 12.07, then 10.50 |
| Two 12pt breaks (control) | 27.60 | 27.75 | Unchanged |
| 18pt list number, 12pt text | 19.44 into the item, 13.80 out of its first line | 19.55, then 15.00 | 19.50, then 13.50–14.25 |
| 18pt list number, 1.15 multiple | 21.48 into the item, 15.84 out | 21.75, then 18.00 | 21.75, then 15.75 |
| 18pt list number, 16pt minimum | 19.44 into the item, 15.96 out | Not captured | 19.50, then 15.75–16.50 |
| 18pt list number, 22pt minimum | 21.96 on every line | Not captured | 21.75–22.50 |
| 18pt list number, double spacing | 33.24 into the item, 27.60 out | Not captured | 33.00–33.75, then 27.00–27.75 |
| 16pt "•" bullet in the 12pt text's Arial | 17.52–17.64 per item, 13.80 when wrapped | 17.25–18.75 | 17.25–18.00 |
| 12pt or 8pt list number (controls) | 13.80 | 13.50–14.25 | Unchanged |

A line's height is its text's largest ascent, line gap included, plus its largest descent, and
an automatic multiple scales that. Three rules complete the picture. A generated list number
raises only its line's ascent: 19.44 is the previous descent plus the 18pt ascent, but the step
out of that line is the 12pt text's 13.80, and at 1.15 the extra 2.07 is 0.15 of the text's own
13.80, not of the taller line; double spacing adds the same 13.80 below the text, so the steps
are 27.60 out and 33.24 into the next item. A minimum is applied to the line with the number's
ascent included: 16pt still yields 19.44, and 22pt holds every line at 22. The same holds for a
bullet in the text's own face, so the rule is the marker's, not the font's: a 16pt Arial "•" over
12pt Arial gives 17.55, its 15.01pt ascent plus the text's 2.54pt descent, not 18.40. A break run
sizes a line only when nothing else is on it: the empty line between two 8pt breaks is 9.20 tall
(2.60 + 9.20 + 11.20 = 23.00 before Word's rounding to 23.04), but a 20pt break
ending a line of 12pt text leaves the next step at 13.80. Alignment changes nothing. The empty
14pt run, the 12pt space among 10pt text and the larger paragraph mark already matched Word.

`prepareMixedLineHeights` (`npm/src/line-metrics.ts`), the paginated and export pass that gives
each visual line its own height, refused centered, right and justified paragraphs and any
paragraph with a `<br>` or a bullet beyond Latin (every "•"), which kept the converter's CSS strut
(the largest run) under every line. It also counted a list number's descent. It now admits any
alignment, a marker glyph beyond Latin (only its font's ascent is used) and the converter's breaks,
which stay inside their runs followed by a direction mark: that mark sizes a line only when the
line holds nothing else. A marker's ascent is kept apart from the text's and raises the line
outside the multiple. `DefineStrutFont` (`WmlToHtmlConverter.cs`) also stopped taking the
paragraph font from a generated marker, the first run of the largest size, so a larger number
no longer sizes every line of its item where CSS alone lays the paragraph out; a mapped symbol
bullet keeps the generic family it rendered in before. Flow HTML, tables, notes, running stories,
fields and columns keep the CSS approximation, whose strut is still the largest text run.

A 46-line paragraph of 12pt lines and empty 8pt break lines breaks after its 38th line in both
Word and the export, and every step on both pages matches. Its first export failed the offline
PageMap check: an empty 8pt line is 12.265638px, which CSS serializes as 12.2656px, one 1/64px
layout unit shorter, so the saved page's twelve empty lines came back 0.14pt shorter than the
live fragment. Line boxes now carry only the six significant digits CSS keeps. One difference remains: after
a paragraph's final break, Word sizes the last, empty line by the paragraph mark (13.80 for a 12pt
mark after an 8pt break), where the export uses the break's size.

## A mapped symbol bullet keeps the replaced font's ascent (#1567)

Word's default bullet is U+F0B7 in Symbol. The converter maps it to U+2022 and drops the Symbol
face, because a browser without Symbol shows a blank box, so the glyph's line lost Symbol's height.
Desktop Word 2024 prints of the issue's fixtures and variants, eight or 32 one-line 12pt Arial
items and a wrapped ninth, in points per item:

| Marker | Word | Docxodus before | Docxodus after |
| --- | --- | --- | --- |
| None, or "•" in Arial (controls) | 13.80 | 13.80 | 13.80 |
| 12pt Symbol bullet | 14.52–14.64, mean 14.61 | 13.80 (issue, Linux); 15.00 here, with Symbol installed | 14.25–15.00, mean 14.62 |
| 16pt Symbol bullet | 18.60–18.72, mean 18.63 | 19.50–20.25 | 18.00–18.75, mean 18.56 |
| 12pt Symbol bullet, 1.15 multiple | 16.56–16.71, mean 16.68 | Not captured | 16.50–17.25, mean 16.66 |
| 12pt Symbol bullet over Courier New | 15.60–15.75, mean 15.67 | Mean 15.09 | Mean 15.66 |
| 12pt Symbol bullet over Times New Roman | 14.64–14.76, mean 14.66 | Mean 14.02 | Mean 14.66 |
| 12pt Wingdings bullet | 13.80 | 13.50–14.25 | 13.50–14.25 |
| 16pt Wingdings bullet | 16.92 | Not captured | 16.50–17.25, mean 16.88 |

Wrapped lines stay at 13.80 (15.84–15.96 at 1.15). Each item is Symbol's ascent, 2059/2048 of an
em, plus the text's descent: 12.06 + 2.54 = 14.61, and 16.09 + 2.54 = 18.63 at 16pt. Symbol's own
descent (450/2048) does not count, which is why the issue's 14.7pt estimate, ascent plus descent,
is 0.1pt high; the same ascent-only rule holds for every list marker (#1565). Wingdings' ascent,
1841/2048, is below Arial's ascent with its line gap at 12pt, so it changes nothing there, and
16pt gives 14.38 + 2.54 = 16.92. Under Courier New the text's deeper descent counts instead.

`SymbolFontMapper` now records each symbol font's ascent (hhea ascender, equal to OS/2 winAscent;
none has a line gap), read from the Windows 11 copies of Symbol, Wingdings, Wingdings 2 and 3 and
Webdings. When it maps a marker glyph, `ConvertRun` puts an empty, zero-width inline-block of
that many ems, standing on the baseline, before the glyph: CSS line layout lifts the line by it
in every view, and `prepareMixedLineHeights` reads it as the marker's ascent in place of the
fallback face the glyph renders in, even when every run shares one font. Exact spacing gets
no box, since its lines never grow. The glyph itself still renders in the generic family the
Symbol declaration names.

## Symbol-font text in body runs and `w:sym`, and font-less private-use characters (#1707)

Word stores a character in a symbol font as the font's own byte, usually moved into the private-use
area: a Wingdings check box is U+F0FE, a Symbol alpha U+F061 (or a bare "a"). Without the font
installed, which is every browser outside Windows and the export, that character draws as a
missing-glyph box, so Wingdings' empty, crossed and checked boxes (U+F0A8, U+F0FD, U+F0FE) all
looked the same. The converter mapped only eight list-marker glyphs (#1567).

```xml
<w:p>
  <w:r><w:t xml:space="preserve">A </w:t></w:r>
  <w:r><w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/></w:rPr>
    <w:t>&#xF0A8; &#xF0FE; &#xF0FD;</w:t></w:r>              <!-- symbol-font run -->
  <w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>  <!-- w:sym -->
  <w:r><w:t>&#xF0A8; &#xF0FE; &#xF0FD;</w:t></w:r>      <!-- the same characters, no symbol font -->
</w:p>
```

| Case | Word | LibreOffice 26.8 (`soffice --headless --convert-to pdf`, Wingdings not installed) | Docxodus before | Docxodus after |
| --- | --- | --- | --- | --- |
| Wingdings run | Wingdings glyphs (font installed with Office) | Linux Libertine G substituted; the three characters draw nothing | U+F0xx in `'Wingdings', serif`: missing-glyph boxes | ☐ ☑ ☒ in the fallback family |
| `w:sym` Wingdings F0FE | ☑ | Drawn in OpenSymbol; the text layer keeps U+F0FE | U+F0FE in Wingdings: a box | ☑ |
| Run in Symbol, text "abg" | αβγ | Drawn in OpenSymbol; the text layer keeps "abg" | "abg" in Symbol: Latin letters where Symbol is missing | αβγ |
| Private-use characters, no symbol font (`w:rFonts` absent or Arial) | The text font's missing-glyph box (Arial) or a boxed question mark (no `w:rFonts`); never a Wingdings glyph | Drawn in the text font (Carlito), which has no glyph: nothing visible; `pdffonts` lists Carlito only | Left as stored | Left as stored |

**Symbol-font runs and `w:sym`.** `SymbolFontMapper` now carries complete tables: Unicode's Adobe
Symbol mapping (`MAPPINGS/VENDORS/ADOBE/symbol.txt`) and the source references of WG2 N4384 for
Wingdings, Wingdings 2, Wingdings 3 and Webdings, which Unicode 7.0 encoded. Both the U+F020–U+F0FF
and the bare U+0020–U+00FF form map. A handful of form-control glyphs map to the older ballot boxes
and marks (U+2610–U+2612, U+2713, U+2717) rather than Unicode 7.0's styled forms, which most fonts
lack. Symbol's bracket and integral pieces, which Adobe maps to its corporate private-use area, and
Wingdings' Windows logo stay unmapped. `ConvertRun` maps a run whose resolved font is one of these,
and a `w:sym` by its `w:font`; a run that maps entirely drops the symbol face, and the line keeps
the replaced font's ascent with the same empty box #1567 gives list markers. Each mapped character is
a non-editable `span[data-docx-symbol-text]` holding the stored character, which the editor counts
and commits instead of the rendered glyph (`atomText` in `npm/src/editor.ts`): the document text is
unchanged, and a glyph beyond the BMP, two UTF-16 units for one stored unit, does not shift offsets.
`ExternalAnnotationProjector`, which finds an annotation in converted HTML by its raw text, reads
the same attribute. The session text, markdown projection, IR and `DocxDiff` keep reading the stored
characters.

**Font-less private-use characters stay as stored.** These are usually a Wingdings box whose font
was lost when the text was pasted elsewhere. The spec's `w:rFonts` character-range rules send
U+E000–U+F8FF to the `w:hAnsi` font (the East Asian font under `w:hint="eastAsia"`), with no rule
that treats a private-use character as a symbol font, and LibreOffice draws it in the text font too.
The same code means different things in different symbol fonts (U+F0B7 is Symbol's bullet and
Wingdings' one o'clock face), so any guess would sometimes draw the wrong symbol. Word 2024 does not
guess either (table below), so Docxodus leaves the character and font as stored.

**What Word 2024 draws (build 16.0.20326, exported to PDF and rasterised).** Each row is one run at 24pt:

| Stored | Word draws | Docxodus |
| --- | --- | --- |
| Wingdings run, U+F0A8 U+F06F U+F0FD U+F0FE U+F0FC U+F0FB | ☐ ☐ ☒ ☑ ✓ ✗ | the same six |
| Wingdings run, bare `o` U+00A8 U+00FD U+00FE | ☐ ☐ ☒ ☑: the bare byte is the same glyph as its U+F0xx form | the same |
| Wingdings U+F036 | an hourglass with the sand settled, no stream | ⌛ U+231B HOURGLASS (U+23F3 is the hourglass *with flowing sand*, a different glyph) |
| One Arial run: `<w:t>I agree </w:t><w:sym w:font="Wingdings" w:char="F0FE"/>` | "I agree" in Arial, then ☑ | the same: each child of a run is converted as a run of its own, so the symbol's font never reaches the text |
| One run: `w:sym` Wingdings F0FE, then `w:sym` Symbol F061 | ☑ α, each in the font it names | ☑ α |
| Wingdings run "ab", then `w:sym` Symbol F061 | ♋ ♌ α | ♋ ♌ α |
| Wingdings run, U+00A0 and U+00AD between letters (bare or as U+F0A0/U+F0AD) | the font's glyphs for bytes 0xA0 and 0xAD (a small square and an eight-pointed star); neither acts as a no-break space or a soft hyphen | U+2B1D and U+1F7CF |
| Symbol run, U+00AD or U+F0AD | ↑ | ↑ |
| Symbol run, U+00A0 or U+F0A0 | the missing-glyph box: Windows' `symbol.ttf` has no glyph at 0xA0 in either cmap | left as stored in Symbol, so it is the same box where the font is installed. Adobe's table has EURO SIGN here, but a euro is not what the document showed |
| U+F0A8 U+F0FE in an Arial run, and in a run with no `w:rFonts` | missing-glyph boxes / boxed question marks | left as stored |
| Tracked-deleted Wingdings U+F0FE (`w:delText`), All Markup | a struck-through ☑ in the revision colour | ☑ inside the deletion markup when deleted content is shown; nothing when it is hidden |

## Character width was ignored inside fixed table cells (#1564)

Wrapping the same uniform paragraph in a fixed 468pt table cell discarded its character
scale. With 12pt Liberation Serif, the word `Copper` at 100%, 80% and 150% measured
35.326, 28.261 and 52.989pt in body export, but 35.326pt for all three in the cell.
LibreOffice measured 35.292, 28.243 and 52.938pt in both owners. The reduced packages
have zero Open XML SDK findings; these are diagnostic prints, without a new Word capture.

The source uses `<w:tblW w:w="9360" w:type="dxa"/>`, fixed layout, a matching grid
and zero cell margins. Its single text run sets `<w:w w:val="80"/>` (or 100/150).
Standalone export now fits scaled cell text after table geometry resolves and paints the
same horizontal scale without changing font height. Each ancestor table must have a proven
fixed width and resolved grid. Adjacent cells keep independent baseline-rounding corrections.

The same uniform automatic-spacing text in a running header or footer is fitted at its
section's resolved width before the running-story height is measured. A linked story is
prepared independently when the next section changes its margins or paper width. Public
PDF regressions cover 80%, 100% and 150% widths, repeated and inherited stories, first/even
selection, changing STYLEREF siblings, glyph height and PageMap geometry. Scaled notes,
mixed runs and field-bearing paragraphs remain outside this bounded extension.
Public regressions cover body/cell controls, continuation pages, bordered and padded repeated
headers, nested fixed tables and merged grids. AutoFit and percentage owners retain their
existing policy. Manual `fitText` was subsequently resolved separately; mixed runs remain
outside the original closure criteria. The fixed-pitch boundary is described below.

## Fixed-pitch cells at an exact line boundary (#1564)

The original 12pt Liberation Mono paragraph contains 65 characters in a 468pt column.
Its TrueType advance is 1229/2048 em per character, totaling 468.076171875pt, so the
raw-font fitter put the final word on the next line. The
[issue author confirmed that Word keeps that word on the first line](https://github.com/JSv4/Docxodus/issues/1564#issuecomment-6701328774).

For unkerned fixed-pitch text, the fitter and word painter now share a nearest-twip
cell advance (7.2pt here), before authored character scaling. This is an inferred,
scoped correction, not a newly captured Word reference or a general rounding rule.
Distinct glyph probes and a per-string additivity check retain proportional and
fallback measurements; glyph outlines keep their true widths. The original 65-cell
case, its 60-cell indented companion, mode 14/15 and left/justified public exports
retain complete text and one page. One-twip-narrower and extra-character controls,
character scaling, kerning, fallback and raw overwide words bound the policy.
The 45 retained proportional Word comparisons remain the regression oracle for
ordinary justification.

## Explicit WordPerfect justification selects against an expanded line (#1550)

`<w:compat><w:wpJustification/></w:compat>` applies to paragraphs with
`<w:jc w:val="both"/>`, including compatibility mode 14. The
[Microsoft implementation note](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oe376/faeffa01-a15f-4e62-b63c-023901149d29)
defines an effective selection width of `actual * (1 + 281/7200)`, followed by
interword compression into the actual width. First-line indentation reduces
actual width before expansion. Glyph advances remain unchanged.

For the original 66-character Liberation Mono example, natural width is
475.277344pt and the 468pt column's selection budget is 486.265pt. The
[issue author's Word print](https://github.com/JSv4/Docxodus/issues/1550#issuecomment-6701327696)
keeps `naps` on that line. Main exported `gulls`; the corrected public PDF
regression ends with `naps`, including when that is the paragraph's final line.
This cites the author's observation; no new Word capture or extreme-condensation
measurement is claimed.

The converter retains the explicit option on the body and pagination staging;
the export import preserves both. `fitWordLines` uses greedy expanded-width
selection for this option, keeping the existing modern policy for other documents.
Selected word advances exceeding actual width cannot fit through gap reduction,
so those paragraphs retain their existing fallback. Mixed runs and other
unsupported paragraph structures remain outside this partial correction.

## Small line minima were omitted for uniform text (#1566)

For 10pt Liberation Serif, `<w:spacing w:line="260" w:lineRule="atLeast"/>`
must raise its approximately 11.5pt natural line to 13pt. The converter retained the
minimum marker but omitted its CSS height below an arbitrary 14pt threshold. Public
PDF export therefore kept the natural pitch. The
[issue author's Word print](https://github.com/JSv4/Docxodus/issues/1566#issuecomment-6701329387)
confirms 13pt. The [ECMA remarks in the Open XML SDK documentation](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.spacingbetweenlines.line?view=openxml-3.0.1)
specify centered text when the minimum exceeds its natural line. The original Word
16pt-on-10pt PDF captured on 2026-11-09 differs: its first baseline is 85.78003pt below
the page top, with a 72pt margin. Retaining the font's natural descent puts the baseline
at 85.83691pt, while centered leading predicts 83.58643pt. `TestFiles/LineSpacingWord`
preserves the exact input, PDF, hashes and observations. This measured compatibility
behavior supersedes the earlier assumption that Word followed CSS centering.

The shared uniform-metrics pass now applies these omitted small minima to the paragraph
and its ordinary runs. It records which heights began as `normal`, so an explicit CSS
override equal to the natural height is not mistaken for the converter fallback.
Repeated preparation and cloned continuations keep the resolved minimum. This path
does not acquire the single-spacing marker or natural-baseline lift used when recovering
a below-natural minimum. Mixed fonts, raised text and richer inline structures retain
their existing guards. The final export/viewer baseline pass validates uniform authored
minima and places their text at the resolved height minus the natural descent. Mixed
line metrics use the same descent policy separately for each line. Neither correction
changes the line's reserved height or overrides an explicit unrelated CSS height.

## EMF Frame maps coordinates but does not clip the drawing (#1554)

The issue's one-rectangle EMF has a base 88-byte header, Frame `(0,0,2646,2646)`
in hundredths of a millimeter, a 1024×768 reference device measuring 320×240mm,
and `EMR_RECTANGLE(10,10,90,90)`. Its picture is 72×72pt. MM_TEXT maps each
logical pixel to 31.25 frame units, so the rectangle extends beyond Frame.
The independently authored Iris benchmark uses a 2400×1800 Frame, a 1200×900
reference device measuring 360×270mm, and rectangle `(12,9,92,68)` in a
96×72pt picture anchored at `(72,90)`pt. Its right/bottom edges are
182.4/171.6pt; the picture frame ends at 168/162pt.

| Renderer | Iris rectangle |
| --- | --- |
| Word | No capture of this input; adjudication pending |
| LibreOffice 25.8.7.3 | Correct mapping, but paint clipped at the picture frame |
| Docxodus before this fix | Whole-image unsupported placeholder |
| Docxodus with this fix | Inline SVG preserves the mapping and visible overflow |

[MS-EMF Header](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-emf/e4a35c41-e8e3-43f9-bc07-a18e99bb866d)
separates reference-device pixels from physical Frame units. The
[rectangle record](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-emf/3c471238-0a02-4992-90a2-bfd2afd98f2a)
stores inclusive bounds: playback does not subtract another endpoint pixel.
`Internal/EmfImage.cs` applies the device mapping and keeps SVG overflow visible;
`ImageInfo.CreateHtmlImage` preserves it through the native, CLI and WASM handlers.
The browser contract paints cosmetic pens at one CSS pixel, including resized
pictures; this is not a claim about Word printer hairline thickness.

The benchmark retains direct LibreOffice captures and uses explicitly labeled
expanded-frame controls for the two overflowing cases. Multiplying Frame and
picture dimensions by 5/4 leaves every painted coordinate unchanged while fitting
the entire drawing inside LibreOffice's clip. The proof limits the control to
uncropped, unrotated, nonwrapping page anchors and compares all other package bytes.
Unknown EMF records still reject the entire image and retain the existing
placeholder/strict-refusal behavior.

## Real metafiles bend the EMF header and blend rules (#1706)

Three things real writers do that a strict reading of MS-EMF would reject:

| Input | What the file says | Spec | Docxodus |
| --- | --- | --- | --- |
| LibreOffice 26.8 `--convert-to emf` | `nRecords` is one less than the records present (the header record is not counted) | `nRecords` counts every record, header included | Accepts a count equal to the records present or one fewer; a count claiming more records still rejects |
| Word's OLE icon preview (`TestFiles/HC044-Embedded-Workbook.docx`, `word/media/image1.emf`) | `EMR_ALPHABLEND` with BLENDFUNCTION `0x01FF8000`: BlendFlags byte `0x80` | BlendFlags MUST be 0 | Ignores BlendFlags; honours BlendOperation (must be AC_SRC_OVER), SourceConstantAlpha and AC_SRC_ALPHA |
| Word thumbnails and OLE previews, LibreOffice EMF export | EMF+ records in `EMR_COMMENT`, with the EmfPlusHeader dual flag set, followed by equivalent GDI records | Dual files carry a complete GDI rendering | Skips EMF+ comments and plays the GDI records; an EMF+-only header (no dual flag) keeps the placeholder |

```text
EMR_ALPHABLEND  xDest=35 yDest=1 cxDest=32 cyDest=32  BLENDFUNCTION=0x01FF8000
                bitmap 32x32, 32 bpp, BI_BITFIELDS, premultiplied alpha
```

`Internal/EmfImage.cs` handles the header count and the blend function; `Internal/DibImage.cs`
unpremultiplies the alpha before encoding PNG. GDI itself plays files by byte length, and
LibreOffice reads its own exports, so neither notices the count. EMF cosmetic pens keep the
one-CSS-pixel rule from #1554, and since the second stage below visible zero-width WMF pens follow it.

## Office's GDI fallback draws with idioms a strict player rejects (#1706)

Office writes a picture it renders as a dual EMF+ file: EMF+ records with the real drawing, then
GDI records that redo it with what GDI can do. Windows makes a WMF from such an EMF when asked.
A corpus of 74 metafiles written on Windows 11 by Word, Excel and PowerPoint 2024 (charts of ten
kinds, shapes, SmartArt, WordArt, tables, symbol text, an equation and embedded-object previews;
each EMF also as a WMF, from PowerPoint's own WMF export or GDI's `GetWinMetaFileBits`) shows what
those GDI records rely on. GDI's behaviour was checked by drawing on a bitmap DC; what Word shows
comes from its filtered-HTML export, which writes a PNG of each picture.

Every one of the 39 Office EMFs that carried EMF+ was dual, and the two embedded-object icon
previews carried no EMF+ at all: no Office or Windows writer in the corpus produced an EMF+-only
file, so those keep the placeholder rather than getting an EMF+ player.

| What the records do | Written by | GDI | Word shows | Docxodus |
| --- | --- | --- | --- | --- |
| A transparent bitmap as two blits to one rectangle, between `TNPP` comments: SRCPAINT with a one-bit mask (white = opaque), then SRCAND with the image (white where transparent) | Word and PowerPoint EMF: chart markers, shadows, glows, WordArt, 3-D charts | Exact over any background | The EMF+ image, with soft alpha | Merges the pair into one PNG with on/off alpha |
| The icon form of the same: SRCAND with the mask (black = opaque), then SRCINVERT with the image | Embedded-object icon previews | Exact | Same as GDI | Same merge |
| `EMR_CREATEDIBPATTERNBRUSHPT`: an 8×8 one-bit DIB in RGB colours | Pattern fills in charts and shapes | Paints the DIB's own colour table, not the text and background colours; tiles in the pixels of the device it plays onto | Stripes a few screen pixels apart | Tiles the bitmap as an SVG pattern in CSS pixels |
| A reference device of 600 dpi (Frame 4.235 hundredths of a millimetre per pixel) | PowerPoint EMF | Brush tiles and hatches are output-device pixels, whatever the reference device | Coarse stripes | Hatches and tiles are sized in CSS pixels; at the reference device's 0.042 mm they were invisible |
| `BEGINPATH`, world scaled by 1/8, the figure, the scale undone, `ENDPATH` | PowerPoint charts | Converts each point to device space as it is added; a geometric pen is realised at the transform in effect when the path is stroked | Drawn | The bracket takes its first figure's transform; stroking it with a geometric pen at another scale keeps the placeholder |
| `META_SELECTCLIPREGION` with index 0, and no region ever created | PowerPoint WMF, `GetWinMetaFileBits` | The null region: resets the clip | Drawn | Resets the clip; any other index keeps the placeholder |
| 471 one-unit `EXCLUDECLIPRECT` strips carving a shape's outline | PowerPoint WMF of gradient and glow shapes | A banded region | Drawn | Consecutive exclusions before anything is drawn become holes in one clip path (one nested `clipPath` each exceeded the depth bound) |
| `SETROP2 R2_NOP` around polygons inside PostScript `BEGIN_PATH`/`END_PATH` escapes | PowerPoint WMF | Leaves the destination unchanged | Nothing drawn | Draws nothing with the pen or brush; PATBLT, a raster operation of its own, still paints |
| `EXTTEXTOUTW` with `ETO_GLYPH_INDEX` and zero characters | Embedded-object icon previews | Draws nothing | Nothing drawn | Draws nothing (glyph-index runs with characters still keep the placeholder) |
| Symbol and Wingdings text as the fonts' codes moved to U+F020–U+F0FF, or as bytes in a WMF | Word EMF; any WMF | The font's glyphs | α β ≥ ∑ ☺ ✓ | Maps through `SymbolFontMapper` and draws in an ordinary font; a code with no Unicode equivalent keeps the placeholder |
| A zero-width pen outlining an arrowhead | PowerPoint WMF | One device pixel | One pixel | One CSS pixel, as EMF cosmetic pens (it was refused) |
| The source EMF split across `META_ESCAPE_ENHANCED_METAFILE` comments ("WMFC") | `GetWinMetaFileBits`, LibreOffice WMF export | Plays the embedded EMF instead of the WMF records | αβ ≤ ± → (the EMF's text) | Plays the embedded EMF; when it cannot, plays the WMF records |
| ANSI text records that lose characters ("αβ ≤ →" becomes "aß = ?"), and one-bit DIBs written without their colour table | `GetWinMetaFileBits` | Unused: the embedded EMF is played | The EMF's text | Unused for the same reason |
| A gradient as abutting strips of solid polygons | Every Office gradient | Aliased, so the strips meet without a seam | The EMF+ gradient | Draws fills that share an edge with the fill before them crisp, so the strips meet without a seam (#1748; before, faint lighter lines showed where strips met) |
| A semi-transparent fill as PATINVERT, a fill with `R2_MASKPEN` and a one-bit pattern, then PATINVERT again | SmartArt with transparency | A dither: the brush where the pattern is black, the destination elsewhere | The alpha, also for a WMF without EMF+ (see below) | The brush through an SVG mask at the pattern's black share (#1748; kept the placeholder) |
| A gradient clipped to an area: its strips under `R2_XORPEN`, the area filled black, the strips again | PowerPoint WMF of a gradient area chart | The strips inside the area, the destination outside | The clipped gradient | The strips through an SVG mask of the area (#1748; kept the placeholder) |
| Equation text as glyph indices (Cambria Math) | Word EMF of an equation | The font's glyphs | Drawn | Keeps the placeholder (see below) |

```text
EMR_STRETCHDIBITS  dest (4925,92) 1151×817  src 576×409  BI_RGB 1 bpp   rop 0x00EE0086 (SRCPAINT)
EMR_STRETCHDIBITS  dest (4925,92) 1151×817  src 576×409  BI_RGB 8 bpp   rop 0x008800C6 (SRCAND)

META_SAVEDC
META_SELECTCLIPREGION  Region=0
META_INTERSECTCLIPRECT 166,166 - 3500,2333
```

`Internal/MetafileCanvas.cs` evaluates a blit's raster operation per pixel from its truth table: a
pixel whose result does not read the destination is drawn or left transparent, and one whose result
does is exact only where the bitmap drawn just before, to the same rectangle, left the destination
known. The fixtures under `TestFiles/Metafiles/office-*` are corpus files; their README records how
each was written.

### Inversions, palette brushes and glyph indices (#1748)

The semi-transparent fill and the clipped gradient are one GDI idiom: content XORed onto the
destination (`R2_XORPEN`, or a PATINVERT blit with a solid brush), a mask painted black, and the
same content XORed again. Where the mask is black the result is the content; elsewhere the passes
cancel, whatever lay beneath:

```text
EMR_BITBLT              (167,167) 3334×938  rop 0x005A0049 (PATINVERT), solid brush #ccd2d8
EMR_SETROP2             R2_MASKPEN
EMR_CREATEDIBPATTERNBRUSHPT  8×8, 1 bpp, colour table black, white   (58 of 64 pixels black)
EMR_FILLPATH            the rounded rectangle
EMR_SETROP2             R2_COPYPEN
EMR_BITBLT              (167,167) 3334×938  rop 0x005A0049 (PATINVERT)
```

The pattern's black share is the alpha the dither stands for. Across the corpus it matched the EMF+
fill of the same shape: 58/64 = 0.906 against EMF+ alpha 0xE6 (0.902), and 32/64 against 0x80.
Word 2024's PDF export of the corpus document shows it renders the idiom the same way: it fills
the EMF version with `ca 0.90196` (the EMF+ alpha) and the WMF version, which has no EMF+, with
`ca 0.90588`, which is 231/255, the dither's 58/64. Its filtered-HTML PNGs looked greyer only
because they blend translucent pixels with a grey matte before storing their alpha. Docxodus draws
the content once through an SVG `mask` whose coverage is that share. Chromium draws nothing through
a mask whose region is ±10⁹ units, so the region is the drawing's bounds.

Pattern brushes that are not in RGB colours, checked by having GDI record and play its own
metafiles: a monochrome brush (`CreatePatternBrush` with a one-bit bitmap, recorded as
`EMR_CREATEMONOBRUSH` with `DIB_PAL_INDICES` and no colour table, or in a WMF as
`META_DIBCREATEPATTERNBRUSH` with `BS_PATTERN` and a black and white table) paints 0 bits in the
text colour and 1 bits in the background colour. A `DIB_PAL_COLORS` brush keeps its WORD palette
indexes, packed in an EMF and in four-byte slots in a WMF, and plays through the default palette
(index 1 #800000, 4 #000080). Docxodus does the same, and refuses palette indexes once the
metafile selects its own palette.

The equation preview's only glyph-index run is one glyph, 958 in Cambria Math, which that font's
`cmap` on the test machine maps to U+221A (√). The file does not carry the character, the
glyph-to-character map is in the font build alone, and a browser cannot draw a glyph by its index,
so the picture keeps its placeholder.

## Missing-font classes differ from native font selection (#1574)

A missing face can declare a class without naming an installed replacement:

```xml
<w:font w:name="Maranta Three">
  <w:family w:val="modern"/><w:pitch w:val="fixed"/>
</w:font>
<!-- The alternative monospaced probe uses only: -->
<w:font w:name="Maranta Four"><w:panose1 w:val="02070309020205020404"/></w:font>
```

The original Maranta fixtures select these names through default `w:rFonts` and
include body text, a tab prefix, header and footer. Swiss/Roman probes and controls
naming installed Liberation faces isolate descriptor handling from font availability.

| Renderer | Swiss / Roman | Modern + fixed / PANOSE monospace |
| --- | --- | --- |
| Word | No capture; adjudication pending | No capture; adjudication pending |
| LibreOffice 25.8.7.3 | Noto Sans / Noto Serif | Noto Serif / Noto Serif |
| Docxodus before this fix | Generic serif / serif | Generic serif / serif |
| Docxodus with this fix | Generic sans-serif / serif | Generic monospace / monospace |

`WmlToHtmlConverter.FontFamilyCss` and `ClassifyFont` now share the font-table
classification for CSS and tab-prefix estimates. An explicit `altName` remains the
first named fallback; fixed pitch, a recognized family, then Latin-text PANOSE
provide the generic class before name heuristics. The
[Microsoft PANOSE definition](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-doc/6063ca18-7f12-41bf-9e6b-eaaecdc315a0)
identifies family type 2 and proportion 9 for the monospaced probe. These descriptors
do not specify a concrete replacement face or guarantee native substitution behavior.

The benchmark preserves all four declared LibreOffice captures as ineligible under
its concrete Liberation-family checks. Swiss/Roman preserve the class while differing
in face; the monospace captures differ in class too. The named controls remain
references only for their own inputs. Eligible declared-input scoring and Word parity
are pending. The standalone export's existing strict-font resolution policy is unchanged.

## A tracked inserted table and the paragraph that closes it (#1626)

Word records a table inserted with Track Changes on as inserted rows with inserted content,
and inserts the empty paragraph that has to follow the table along with it. From the
Word-authored `TestFiles/RP/RP001-Tracked-Revisions-01.docx` (`Application: Microsoft Office
Word`; rsids and run properties trimmed):

```xml
<w:tbl>
  <w:tblPr>…</w:tblPr>                     <!-- no w:tblPrChange, no w:tblGridChange -->
  <w:tblGrid>…</w:tblGrid>
  <w:tr>
    <w:trPr><w:trHeight w:val="377"/><w:ins w:id="4" w:author="Author"/></w:trPr>
    <w:tc>…<w:p>
      <w:pPr><w:rPr><w:ins w:id="5" w:author="Author"/></w:rPr></w:pPr>
      <w:ins w:id="6" w:author="Author"><w:r><w:t>Name of the preparations</w:t></w:r></w:ins>
    </w:p></w:tc>…
  </w:tr>…                                  <!-- every row: trPr/ins, content ins, mark ins -->
</w:tbl>
<w:p><w:pPr>…<w:rPr><w:ins w:id="38" w:author="Author"/></w:rPr></w:pPr></w:p>  <!-- empty, inserted -->
```

The same file deletes a table the mirror-image way: every row `w:trPr/w:del` and the empty
paragraph after it `w:pPr/w:rPr/w:del`.

| | Tracked `InsertTable` | Closing paragraph's revision |
|---|---|---|
| Word | rows, runs and marks inserted, as above | inserted with the table |
| Docxodus before #1626 | refused with `tracked_operation_unsupported` on every document | — |
| Docxodus with #1626 | the same encoding | inserted, and listed inside the table's one `RowInsert` revision |

Why the closing paragraph matters: a table cannot end a table cell or the body, and two tables
with nothing between them read as one table. So the paragraph after an inserted table often
exists only because of the table, and resolving the table's rows without it can leave a cell
ending in a table, a body ending in a table, or two tables fused. Docxodus now recognises that
paragraph (`RevisionOps.ClosesTable`: a table before it, and only the end of its cell or the
body, the section properties or another table after it, looking past range markers and the edges
of content controls and custom XML elements) and uses it twice. The revision
registry attaches an empty closing paragraph whose mark the same edit revised to the row
revision of the wholly revised table before it (`ClosingTableGroup`; never a section-break
paragraph, another author's, or a blank line the table does not need). And resolving any
revision keeps a closing paragraph while its table survives, stripping only the mark. Across
the 102 revision-bearing documents in `TestFiles/`, accept-all and reject-all produce
byte-identical bodies and the same revision counts before and after the change. In RP001
the paragraph after the inserted table is followed by more text, so it is not a closing
paragraph in this sense and stays its own revision.

Range markers do not keep two tables apart (#1649). Word 2024 opens `w:tbl`, `w:tbl` as one
two-row table, and also `w:tbl`, `w:bookmarkStart`, `w:bookmarkEnd`, `w:tbl`; only a paragraph
between them leaves two tables. `InsertTable` used to check only the element directly after
the new table, so a table placed after a table anchor, before a paragraph that follows a
table, or next to a block-level bookmark marker fused with its neighbour or ended its cell.
It now looks for the nearest block on both sides past range markers
(`RevisionOps.SiblingBlock`) and adds the empty paragraph on whichever side needs one. When
changes are tracked, a paragraph added before the new table is inserted with it, and the
registry attaches it to that table's revision the same way as the one after it.

Nor do a permission marker or the edge of a content control (#1861):

Two `w:body` fragments, each opened in LibreOffice 25.8.7 as written (no Docxodus operation involved):

```xml
<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>T1</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
<w:permStart w:id="1" w:edGrp="everyone"/><w:permEnd w:id="1"/>
<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>T2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
<w:p/><w:sectPr/>
```

```xml
<w:sdt><w:sdtContent><w:p><w:r><w:t>A</w:t></w:r></w:p>
  <w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>T1</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
</w:sdtContent></w:sdt>
<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>T2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
<w:p/><w:sectPr/>
```

In Docxodus the same shapes arise from `MoveBlock` moving the paragraph that stood between the two tables
out from between them (before #1861 no paragraph was added).

| | Permission markers between two tables | A control's edge between two tables |
|---|---|---|
| Word | not measured | not measured |
| LibreOffice 25.8.7 | one two-row table | one two-row table |
| Docxodus before #1861 | no paragraph added | no paragraph added |
| Docxodus with #1861 | paragraph added | paragraph added |

`InsertTable`, `MoveBlock` and `MoveBlockRange` see past both when they decide whether a table needs the
paragraph (`DocxSession.KeepTablesApart`), and resolving a revision (`RevisionOps.ClosesTable`) asks the
same question (`DocxSession.TablesMeet`), so it keeps the paragraph between two tables that only a
content control's edge, a custom XML element's edge or a permission marker would otherwise separate.

One placement has no reversible encoding: right after a paragraph whose mark is a pending
insertion and which keeps something once it is rejected, such as the first half of a pending
tracked split. Rejecting that mark has to merge the paragraph into the next one, and
Docxodus's resolver cannot merge a paragraph across a table: after a tracked split of `Bravo`
and a tracked table between `Br` and `avo`, reject-all left `Br | avo` instead of `Bravo`, and
a bookmark in an inserted paragraph before such a table was dropped instead of moving into the
next paragraph. `DocxSession.InsertTable` refuses that shape (`SplitsPendingParagraphJoin`). A
table after a paragraph holding only inserted runs (directly or in a hyperlink) is fine,
because rejecting empties that paragraph and removes it.

## The last line on a page needs only its text height (#1571)

Word puts an auto multiple's extra leading below the text (#908) and lets it run past the bottom
margin. The issue's fixtures (12pt Times New Roman, one-line paragraphs, `w:line="480"` or `"360"`,
text area = 23 or 31 full pitches plus a remainder set through `w:pgMar/@w:bottom`) and 0.05pt
variants were exported from Word 2024 (`ExportAsFixedFormat`) and counted on page 1.

| Fixture (remainder) | Word 2024 | Docxodus before | Paginated view after |
| --- | ---: | ---: | ---: |
| double, 13 / 13.25 / 13.5 / 13.7pt | 23 | 23 | 23 |
| double, 13.75 / 13.8 / 14 / 15 / 20 / 25pt | 24 | 23 | 24 (15pt tested) |
| 1.5-spaced, 13.7pt / 13.75pt / 15pt | 31 / 32 / 32 | 31 at 15pt | 32 at 15pt |
| one double-spaced paragraph of 1399 words, 13.5pt / 13.75pt / 15pt | 23 / 24 / 24 | 23 at 15pt | 24 at 15pt |
| single + 10pt after, 13.75pt / 13.85pt / 15pt | 26 / 27 / 27 | 27 / 27 / 27 | unchanged |

The threshold is the line's natural single-line height, unrounded: 2355/2048 x 12 = 13.7988pt for
Times New Roman. With that value, and pitches of 2 x and 1.5 x it, every remainder in the table
sorts the same way Word does. Bottom margins are whole twips, so no finer bisection is possible.
Whole paragraphs and fragments split inside a paragraph follow the same rule. Spacing after is a
separate allowance: a single-spaced line still needs its full 13.8pt (26 lines at 13.75pt). Docxodus
fits 27 there, a separate sub-twip difference in its line height that this fix does not address.

`PaginationEngine` measures `MeasuredBlock.trailingLeadingPt`, the leading below the last line's
text, for converter runs that carry the automatic-spacing lift. It uses that one fit height for
whole blocks and for fragment heads, and a block placed by it gets a declared
`--docx-word-text-height`, so its box ends at the text. The export's Word-text pass used to remove
the lift from the uniform runs it fits, so those paragraphs kept the full-line test and standalone
PDF export printed 23 lines at the 15pt remainder. It now keeps every run's converter offset, for
unchanged and for re-wrapped lines, because the vector painter places baselines from the paragraph
box whatever the DOM offset is. The shared fit applies in export too: 24 lines at 15pt and 23 at
13pt, pinned by `export-last-line-leading.spec.ts`.

## A paragraph that cites a note keeps its leading beside the note band (#1738)

The rule above holds at the page foot. Above a note band it depends on the paragraph and on the
compatibility mode. The issue's fixture is five justified paragraphs at double spacing, each citing
a one-line note about 70% of the way through, with no settings or styles part:

```xml
<w:p><w:pPr><w:spacing w:after="0" w:line="480" w:lineRule="auto"/><w:ind w:firstLine="720"/><w:jc w:val="both"/></w:pPr>
  <w:r><w:t xml:space="preserve">In season 5 the orchard crew pruned row 1, … compared it with the estimate</w:t></w:r>
  <w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="5"/></w:r>
  <w:r><w:t xml:space="preserve"> kept in the shed. …</w:t></w:r></w:p>
<!-- footnotes.xml: <w:footnote w:id="5"><w:p><w:pPr><w:spacing w:after="0"/></w:pPr>… one line …</w:p></w:footnote>,
     separators at w:line="240" -->
```

Without a styles part Word sets it in Aptos 12pt (the missing-`w:rPrDefault` case of #1576), where
the converter uses Times New Roman 10pt. The comparison fixtures therefore add a styles part stating
Times New Roman 10pt and `w:line="278"` as document defaults, the converter's values. Word 2024
(16.0.20326) saved each as PDF (`SaveAs2`). A body line is then a 23pt line box holding 11.5pt of
text, and a note line is 13.3pt. Without `w:compat` Word opens the files in compatibility mode 12;
mode 14 lays out every row below the same way. LibreOffice was not available on the test machine.

| Fixture | Word 2024, mode 12 or 14 | Word 2024, mode 15 | Docxodus 16.0.0 | Fixed |
| --- | --- | --- | --- | --- |
| five paragraphs (the issue) | p1: 23 lines, notes 1–4; p2: the citing line, the last line, note 5 | same | export fails: "A footnote continuation is clipped" | as Word |
| six paragraphs | p1: 23 lines, notes 1–4; p2: 7 lines, notes 5–6 | not run | fails | as Word |
| paragraph 1 cites two notes, paragraph 5 none | 1 page: 25 lines, notes 1–5 | p1: 23 lines, notes 1–5; p2: 2 lines | fails | as mode 14 (as Word in mode 15 since #1751) |
| widow control off | 1 page: 25 lines, notes 1–5 | p1: 24 lines, notes 1–5; p2: 1 line | fails | as mode 14 (as Word in mode 15 since #1751) |
| widow control off, note 5 four lines long | p1: 24 lines, notes 1–4, two lines of note 5; p2: 1 line, the rest of note 5 | not run | fails | p1 holds three lines of note 5 |
| widow control on, note 5 four lines long | p1: 23 lines, notes 1–4; p2: 2 lines, note 5 | not run | as Word | as Word |
| four paragraphs (control) | 1 page | not run | 1 page | 1 page |
| `w:line="360"`, eight paragraphs (control) | p1: 32 lines, notes 1–6; p2: 8 lines, notes 7–8 | not run | as Word | as Word |

Threshold sweeps isolate the rule. Each case is a fresh page holding one exact-height spacer line,
then the double-spaced test text. R is the room the spacer leaves above the band of every note on
the page, stepped by 0.5pt:

| Case | Mode 12: Word keeps the text from | Mode 15 |
| --- | --- | --- |
| one test line, no notes on the page | R = 11.5pt, its text height (#1571) | 11.5pt |
| one test line, the spacer cites the note (exact 12pt separator and note) | R = 11.5pt | 23pt, its full line box |
| one test line that cites the note (exact 12pt separator and note) | R = 23pt | 23pt |
| three lines A, B, C under widow control, B or C cites, notes as in the issue | R = 67.5pt: 3 × 23pt less the note's own 1.8pt of leading; below that the paragraph moves whole with its note | not run |
| the same without widow control, B cites | A and B from R = 44.5pt (B's full box less 1.8pt), C from R = 57.5pt (C's text height) | 46pt and 69pt, full boxes |

In mode 15 the note band clears the full line box of the body above it: only at the page foot does
a line's leading run past. Before mode 15 a line that brings no note may end the page at its text
height above the band, as at the page foot. The exception is a paragraph under widow control that
brings notes: Word lays its lines on the page out together beside those notes, leading included.
When they do not fit, the paragraph breaks before the citing line if widow control allows, and that
line moves to the next page with its note. Without widow control the test is per line: a citing
line keeps its full box, and a later last line needs only its text. The band's own last line also
ends at its text height before mode 15 (the 1.8pt), but not in mode 15.

Docxodus measured a whole paragraph by its text height even when it brought notes, but measured a
paragraph head beside its notes by its full height (`tryFragmentParagraph`). The note band's cap,
which keeps the band off body already placed (`noteBandLimit`), also counted the full height. In the
issue the fit test gave five notes a 78.1pt band beside the fifth paragraph, counting its last
11.5pt of leading as free; the cap then allowed only 73.2pt, so note 5 was clipped. `PaginationEngine`
now measures a paragraph under widow control by its full height beside the notes it brings, so the
issue's citing line moves to page 2 through the existing note-aware split. When a block's clone ends
at its text height (`droppedLeadingPt`), the cap gives that leading to the band. A block the band
expands beside is cloned after its notes are packed, so it too ends at its text height when they
take its leading.

Not modelled: the band's own last-line leading before mode 15; and a paragraph without widow control
whose last line on the page is its citing line (the four-line note above). Test:
`export-footnote-page-bottom.spec.ts`.

### Compatibility mode 15 (#1751)

Until #1751 Docxodus laid out mode 15 pages as mode 14 does, so a page with notes held one more line
than Word. The fit height (`PaginationEngine.fitHeightPt`) now takes whether notes sit below the
block: the page's band already holds some, or the block brings some. From mode 15 such a block needs
its full line box, so the last line above a band keeps its leading, while on a page without notes it
still runs past the foot. A paragraph head is held to the same rule against the notes already on its
page; a head that cites a note was already measured at full height beside it. The converter already
stated the mode on the staging element (`data-docx-compatibility-mode`); an unstated mode reads as
before mode 15.

The export's text fitter needed one more change. When it split a paragraph, `createParagraphFragment`
trimmed the head's last line to its text height on the assumption that a head always ends its page
with its leading past the edge (#1375). In mode 15 that let the head of the uncited fifth paragraph
end 11.5pt early, the 2-line tail then fitted on page 1 after it, 11.5pt too close to the head's last
line, and the page held all 25 lines. The trimmed head also still reported that leading through
`lastLineTrailingLeadingPt`, so before mode 15 its fit height subtracted it twice. The splitter now
leaves the leading the paginator measures to `fitHeightPt` and `droppedLeadingPt`, and trims
only the leading the paginator does not measure, as before.

The test fixtures, re-measured in Word 2024 (16.0.20326) through `Range.Information` (page and
vertical position of every word, and each note's first character). They state Liberation Serif,
which Word substitutes with Times New Roman, the same metrics; without `w:compat` Word opens them in
mode 12.

| Fixture | Word 2024, mode 12 | Word 2024, mode 15 | Docxodus before #1751, mode 15 | Fixed |
| --- | --- | --- | --- | --- |
| paragraph 1 cites two notes, paragraph 5 none | 1 page: 25 lines, notes 1–5 | p1: 23 lines, notes 1–5; p2: 2 lines | as mode 12 | as Word |
| widow control off | 1 page: 25 lines, notes 1–5 | p1: 24 lines, notes 1–5; p2: 1 line | as mode 12 | as Word |
| the issue's five paragraphs (control) | p1: 23 lines, notes 1–4; p2: 2 lines, note 5 | same | as Word | as Word |
| one double-spaced test line at the page foot, no notes (control, `pagination-last-line-leading.spec.ts`) | its text height fits (the sweep above) | the same | as Word | as Word |

## Fractional whole-number measures truncate in Word (#1622)

The schema types are whole numbers (`w:sz` is ST_EighthPointMeasure; `w:gridCol/@w:w`,
`w:trHeight/@w:val` and `w:cols/@w:space` are ST_TwipsMeasure), but non-Word producers write bare
decimals such as `<w:top w:val="single" w:sz="4.5"/>` or `<w:gridCol w:w="4000.5"/>`. Original
minimal fixtures (Times New Roman, one fixed-layout two-column table or one bordered paragraph)
were opened read-only in Word 2024; the table records what Word holds (`Document.WordOpenXML`)
and reports through the object model.

| Markup | Word 2024 | Docxodus 15.1.0 | Fixed converter |
| --- | --- | --- | --- |
| `w:sz` 4.5 / 4.6 / 5.5 / 8.9 / 12.75 in `w:pBdr`, `w:tblBorders`, `w:tcBorders` | opens; holds 4 / 4 / 5 / 8 / 12 | conversion fails | 4 / 4 / 5 / 8 / 12 |
| `w:gridCol w:w` 4000.5 / 4000.6 / 4001.5 | opens; 4000 / 4000 / 4001 (column 200pt / 200pt / 200.05pt) | conversion fails (15.0.0: 200pt) | 200pt / 200pt / 200.05pt |
| `w:cols w:space` 720.5 / 720.9 | opens; 720 (36pt) | conversion fails | 36pt |
| `w:trHeight w:val` 600.5 / 600.9375 (exact) | opens; 600 (30pt) | 30.025pt / 30.0469pt | unchanged |
| `w:gridCol w:w="1e3"` | "The file appears to be corrupted" | conversion fails | conversion fails |

Word truncates toward zero, as `WordprocessingMLUtil.AttributeToTwips` already did. The failing
sites read these attributes with `XAttribute` integer casts (`XmlConvert.ToInt32`). The `w:gridCol`
case was a 15.1.0 regression: the exact table-border pass added that release cast every grid width,
while the column group had always used `AttributeToTwips`. Border sizes now read through
`WordprocessingMLUtil.BorderSize`, which shares the twip parser's invariant number syntax without
units; grid widths and column spacing use `AttributeToTwips`. Exponents, NaN, infinities, comma
decimals and values outside the Int32 range still fail. Row heights keep the fractional twips adopted
for #1436, a sub-twip (under 0.05pt) difference from Word's truncation.

## Compare: documents with different default paragraph spacing (#1576)

Two documents carry the same three paragraphs, one word apart, and differ in default paragraph
spacing. `wide-spacing` declares it in the document defaults, `tight-spacing` declares the
built-in values there, and `no-spacing` has no `w:pPrDefault` at all:

```xml
<!-- wide-spacing: styles.xml -->
<w:docDefaults>
  <w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault>
  <w:pPrDefault><w:pPr><w:spacing w:after="200" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>
</w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<!-- tight-spacing: the same, with w:after="0" w:line="240"; no-spacing: no w:pPrDefault -->
```

The `normal-*` variants move the same two spacings from the document defaults into the
`Normal` style. The `*-4p` variant adds a fourth paragraph to the revised document, and
`*-same` removes the word change, so spacing is the only difference.

### What Word's Compare produces

Word 2024, `Application.CompareDocuments` with the Review > Compare defaults (new document,
word level, every comparison option on). Spacing is shown as after / line; y is the top of
paragraphs 1–3 in points, from `Range.Information`. The no-spacing document lays out at
8 pt / 1.16 lines in Word (see below).

| Original → revised | Result `w:docDefaults` | Style revision | Review view | Accept All | Reject All |
| --- | --- | --- | --- | --- | --- |
| wide → tight | revised's (`<w:pPrDefault/>`) | none | 0 / single, y 72, 86, 99.5 | same | same |
| tight → wide | revised's (200 / 276) | none | 10 pt / 1.15, y 72, 98, 123.5 | same | same |
| wide → no-spacing | revised's, as Word reads it (160 / 278) | none | 8 pt / 1.16, y 72, 96, 120 | same | same |
| no-spacing → wide | revised's (200 / 276) | none | 10 pt / 1.15 | same | same |
| wide → tight-4p, tight-4p → wide | revised's | none | revised spacing | revised | revised |
| wide → tight-same, tight-same → wide | revised's | none; 0 revisions | revised spacing | revised | revised |
| normal-wide → normal-tight | Word's stock (160 / 278) | `Normal`: `w:pPrChange` (old 200 / 276) and `w:rPrChange` (old sz 24) | revised | revised | original |
| normal-tight → normal-wide | Word's stock | `Normal`: both markers, revision type 13 "Style Definition" | revised | revised | original |
| no `w:docDefaults` → wide | revised's (200 / 276) | `Normal` (its definition differs): old = 160 / 278 and Word's stock run properties | revised | revised | original |

No paragraph receives direct spacing and no `w:pPrChange` appears in `document.xml`. Settings
carry Word's usual compatibility list and no `w:trackRevisions`.

Word's rule, stated in the documents' properties: the result takes the **revised** document's
`w:docDefaults` and records nothing for them. A style whose definition differs is tracked as a
style-definition revision whose old payload is the original's effective formatting (both
`w:pPrChange` and `w:rPrChange`, values resolved through the original's defaults). The rule does
not depend on which side has more paragraphs; swapping the roles swaps the result. When only the
document defaults differ, Word's Reject All therefore keeps the revised spacing.

### What Docxodus does, and why it does not copy Word

`DocxCompare` keeps the original's `w:docDefaults` and records the difference on the styles
that use them: `Normal`'s current properties state the revised spacing and its `w:pPrChange`
holds the original's (`IrMarkupRenderer.ApplyDocDefaultsStyleProjection`; differing definitions
take the raw-payload branch of `TrackStyleDefinitionChanges`). The review view and Accept All
therefore match Word's: both show the revised document's spacing. Reject All deliberately
differs. Copying Word's untracked adoption would make Reject All return the revised spacing,
which breaks the guarantee that rejecting every change gives back the original. Where the definitions
differ, Word tracks the change too, and the two outputs agree.

`DocxDiffSettings.UntrackedFormattingSource = Revised` asks for Word's rule instead: the result takes the
revised document's `w:docDefaults` and records nothing for them. It is also the way to an accepted view that
looks like the revised document when the difference cannot be recorded on the styles: fonts that come from a
theme, a changed theme, or a table style's borders and shading.

Opening Docxodus's redlines in Word showed one real defect. Word's Reject All restores a style
from its `w:pPrChange` and `w:rPrChange` together, and a style with only a `w:pPrChange` has its
run properties reset to Word's built-ins. After Reject All, Word had written
`<w:rPr><w:sz w:val="20"/></w:rPr>` on `Normal`: the original's spacing came back, but at
10 pt (y 72, 95, 118.5 against the original's 72, 98, 123.5). Docxodus's own
`RevisionProcessor` was unaffected. The raw-payload branch already wrote both markers, which is
why the `normal-*` pairs rejected correctly. The docDefaults projection and the changed-parent
path (`TrackStyleParentChange`) wrote only the marker for the slice that changed. Both now
archive every slice a revised style owns, as Word's own output does.

| Docxodus redline opened in Word | Review | Accept All | Reject All, before | Reject All, after |
| --- | --- | --- | --- | --- |
| wide → tight | 72, 86, 99.5 | 72, 86, 99.5 | 72, 95, 118.5 (10 pt) | 72, 98, 123.5 (12 pt), as the original |
| tight → wide | 72, 98, 123.5 | 72, 98, 123.5 | 72, 83.5, 95 (10 pt) | 72, 86, 99.5 (12 pt), as the original |
| wide → tight-4p | 72, 86, 99.5, 113.5 | same | 72, 95, 118.5 (10 pt) | 72, 98, 123.5 (12 pt), as the original |
| normal-wide → normal-tight (control) | 72, 86, 99.5 | 72, 86, 99.5 | 72, 98, 123.5 | unchanged |

### A styles part without `w:pPrDefault` is not single-spaced in Word

Word lays out `no-spacing` at 8 pt after and 1.16 lines (y 72, 96, 120), and writes
`w:after="160" w:line="278"` into the compare result. An element that is present, even empty, is
taken as written. Measured in Word 2024 (16.0.20326), three one-line 12 pt Times New Roman
paragraphs, `Range.Information(wdVerticalPositionRelativeToPage)`:

| `word/styles.xml` | Word: after / line | Paragraph tops (pt) |
| --- | --- | --- |
| `w:docDefaults` with only `w:rPrDefault` | 8 pt / 1.16 | 72, 96, 120 |
| `<w:docDefaults/>`, no `w:docDefaults`, an empty `w:styles`, or no styles part | 8 pt / 1.16 | 72, 96, 120 |
| the same in compatibility mode 14, with no `w:compat`, or with a Calibri-era theme part | 8 pt / 1.16 | 72, 96, 120 |
| missing default, `Normal` sets only `w:after="0"` | 0 / 1.16 | 72, 88, 104 |
| missing default, `Normal` sets only `w:line="240"` | 8 pt / single | 72, 94, 115.5 |
| `<w:pPrDefault/>`, `<w:pPrDefault><w:pPr/></w:pPrDefault>`, or a `w:pPr` holding only `w:jc` | 0 / single | 72, 86, 99.5 |
| explicit `w:after="0" w:line="240"` (control) | 0 / single | 72, 86, 99.5 |

So Word supplies `<w:spacing w:after="160" w:line="278" w:lineRule="auto"/>` as the paragraph
default exactly when `w:pPrDefault` is missing, and styles and direct formatting override it one
attribute at a time like any declared default. The line value is 278 with or without a theme part
(Word's *compare* backfill writes 259 for a themed original; its layout does not).

The values are built into Word, not read from the installation's Normal template. The same
documents measured the same in a Word instance started with `/a` (no Normal template or add-ins),
and in an instance whose user-templates folder held a copy of `Normal.dotm` changed to
`w:after="400" w:line="480"` and 20 pt text: a new blank document there took the changed
defaults (20 pt after, double spacing), and the probes still laid out at 8 pt / 1.16.

Docxodus read a missing `w:pPrDefault` as 0 / single, as the schema's defaults say, so every
paragraph of such a document sat closer together than in Word, and a redline whose revised side
lacked the default recorded single spacing that Word then showed on Accept All. Every reader of
the paragraph defaults now goes through `WordStockDocDefaults.ParagraphProperties`, which returns
the declared `w:pPr` when `w:pPrDefault` is present and Word's spacing when it is not:
`FormattingAssembler` (rendering, pagination, style introspection), `IrReader` (the comparison's
effective formats) and `IrMarkupRenderer` (the styles a redline records). Tests:
`MissingParagraphDefaultTests`.

Not changed: a missing `w:rPrDefault` is analogous in Word. The same probes with `w:pPrDefault`
but no `w:rPrDefault` set their text in the theme's minor font at 12 pt with 1 pt kerning (Aptos
with no theme part, Calibri with a Calibri-era theme), where an empty `<w:rPrDefault/>` gives
Times New Roman 10 pt. Docxodus reads both as Times New Roman 10 pt.

### Code and tests

- `Docxodus/Ir/Diff/IrMarkupRenderer.cs`: `ApplyDocDefaultsStyleProjection` and
  `TrackStyleParentChange` archive both property slices of a revised paragraph style.
- `DocxCompareDefaultSpacingTests`: for every pair above, through `DocxCompare.Compare`, the
  redline's current formatting and Accept All give the revised spacing, Reject All gives the
  original's, and the package validates; the same with a paragraph added.
  `SpacingRevisionArchivesTheOriginalsRunPropertiesToo` pins both markers on `Normal`, with
  the `Normal`-style pairs as controls.
- `DocxDiffStyleParentTests.ParentChange_ArchivesBothPropertySlices`: the changed-parent path,
  with a run-property change as the control.

## Embedded fonts (#1575)

```xml
<w:font w:name="Packaged Probe">
  <w:embedRegular r:id="rIdF" w:fontKey="{6F1D2A10-3B4C-4D5E-8F60-718293A4B5C6}"/>
</w:font>  <!-- word/fonts/font1.odttf: the program, its first 32 bytes XOR the reversed GUID -->
```

Measured in desktop Word 2024 (Windows, `ExportAsFixedFormat`, PDF fonts read with PyMuPDF) on the
one-line "Tide tables for the north quay" document at 12pt. The probe font's glyphs advance 0.9em,
so the embedded face prints the line 324.0pt wide.

| Variant | Word prints | Line width | Docxodus before | Docxodus after |
|---|---|---|---|---|
| The issue's font (no name ID 4, OS/2 code pages 0) | Calibri | 145.33pt | Times New Roman | embedded face |
| Same with a full name (ID 4) only | Arial | 156.1pt | substitute | embedded face |
| Full name and Latin-1 code page bit | embedded face (`___WRD_EMBED_SUB_45`) | 324.0pt | substitute | embedded face |
| No `w:fontKey`, plain program in the part | embedded face | 324.0pt | substitute | embedded face |
| No `w:embedTrueTypeFonts` in settings | embedded face | 324.0pt | substitute | embedded face |
| Wrong key, or part truncated to 200 bytes | Calibri | 145.33pt | substitute | warning, then fallback |
| Four slots, advances 0.9/0.7/0.5/0.3em | each slot in its style | 118.8/67.2/60.0/54.0pt | substitute | each slot in its style |
| A different same-name font installed per user (0.4em) | the installed font, every style | 144.0pt | (local: installed) | local, when enabled |

**Analysis.** Word does use embedded fonts, whatever `w:embedTrueTypeFonts` says (that setting
only controls saving), and binds each `w:embed*` slot to its style. Two of its rules are not
OOXML's. First, an installed family beats the document's copy entirely: with only an installed
regular, Word synthesized bold and italic from it rather than use the embedded bold and italic
faces. Second, Windows will not load an embedded program without a full name (name ID 4), and
font mapping rejects one whose OS/2 code page bits miss the `w:charset` it is used for, so the
issue's synthetic font prints in a fallback. Real embeddings come from installed fonts that have
both, so Docxodus does not reproduce those two load checks; it applies its own decoding and OS/2
embedding-rights checks instead.

**Code.** `npm-export/src/fonts/document.ts` reads and de-obfuscates the parts;
`npm-export/src/fonts/resolver.ts` (`withDocumentFaces`, `withLocalFaces`) places them after an
explicit directory and an enabled local family, and before substitution.

---
## Installed fonts measured three quarters of their width (#1659)

Where a run's font is installed, `MetricsGetter.GetTextWidth` measures it with SkiaSharp. It set the
Skia font size to the run's point size, so it returned points, while its three callers
(`WmlToHtmlConverter`, `WordprocessingMLUtil.CalcWidthOfRunInTwips` and `HtmlToWmlConverter`) convert
from 96-DPI pixels, as the System.Drawing measurement it replaced returned. Every installed font
therefore measured 72/96 of its width. A missing font takes the character estimate instead, which
already converted points to pixels. So the same document laid out differently on a host with the font
(Windows, with Times New Roman) than on Linux CI, where the font is missing.

| Text, 10 pt Times New Roman | Word 2024 | Docxodus, font installed, before | after |
| --- | --- | --- | --- |
| "the parties agree that the supplier shall deliver the services" | 233.5 pt (`Range.Information` x after minus x before) | 175 pt | 233.25 pt (311 px) |

Before the fix, a tab after that text in a 3-inch column was laid out as though the text fit on one
line. Skia now measures at the pixel size (`sz / 2 * 96 / 72`), and the fallback estimates inside
`GetTextWidth` use the same unit. `MgTests.MG004` pins the unit on any host, and
`TabAfterWrappingTextTests` and `RightTabLeaderLineTests` now pass with the font installed as well as
without it.

## An empty paragraph that only carries a section break (#1572)

```xml
<w:p><w:r><w:t>Line above.</w:t></w:r></w:p>
<w:p><w:pPr><w:sectPr>…</w:sectPr></w:pPr></w:p>   <!-- no runs: it only ends the section -->
<w:p><w:r><w:t>Line below.</w:t></w:r></w:p>
```

The specification says nothing about the height of this paragraph. Word 2024 sets its mark at the
end of the preceding paragraph's last line (`Range.Information` puts it at that line's y, right of
its text), so it has no line of its own. Its spacing before and after, its run size and the type of
the next section make no difference. With no paragraph line before it, it keeps a line: first in the
body, directly after a table, or first on the new page its own next-page section opens. A page break
paragraph's last line is the break's line, so an empty next-page mark after a page break stays on
that page and the next section starts on the following one. Measured from Word's PDFs (Times New
Roman 12 pt, Letter, compatibility mode 15 unless stated; a single line steps 13.80 pt):

| Fixture (next section) | Word 2024 | Docxodus before | Docxodus after |
| --- | ---: | ---: | ---: |
| No paragraph between (control) | 13.80 | 13.80 | 13.80 |
| Plain empty paragraph between (control) | 27.60 | 27.59 | 27.59 |
| Text paragraph carrying the break (control) | 13.80 twice | 13.80 twice | 13.80 twice |
| Empty mark (continuous) | 13.80 | 27.59 | 13.84 |
| Empty mark, 8 pt after and 1.08 lines, all three paragraphs (continuous) | 22.92 | 45.78 | 22.94 |
| Empty mark with 12 pt before (continuous) | 13.80 | 39.59 | 13.84 |
| Empty mark with a 28 pt mark run (continuous) | 13.80 | 45.99 | 13.84 |
| Empty mark holding only a bookmark (continuous) | 13.80 | 27.59 | 13.84 |
| Empty mark (continuous, two columns) | 13.80 | 27.59 | 13.84 |
| Empty mark ending a one-line two-column section (continuous) | 13.80 | 13.80 | 13.80 |
| The same section with the break on its one line (control) | 13.80 | 7.04 | 13.80 |
| Empty mark directly after a table: cell line to next line | 27.60 | 27.83 | 27.83 |
| Empty mark first in the body: next line's top | one line | one line | one line |
| Two empty marks, the second opening a next-page section | 2 pages, second mark a line | same | same |
| Page break, empty mark (next page), twice; modes 12 and 15 | 3 pages | 5 pages | 3 pages |
| Empty marks only (next page, control) | 3 pages | 3 pages | 3 pages |
| Page break, mark with text (next page, control) | 5 pages | 5 pages | 5 pages |
| Page break, empty mark (continuous) | 2 pages, next line tops page 2 | 2 pages, a blank line first | 2 pages, next line first |

Docxodus recognises the paragraph in `InsertAppropriateNonbreakingSpacesTransform`, where empty
paragraphs are already found, before the body's final `w:sectPr` is moved onto the last paragraph,
so only a break inside the body qualifies (`IsSectionMarkOnly`). It marks it as a structural
paragraph, which `ConvertParagraph` already lays out as a one-twip box with no margins (the same
treatment as a nested table's cell-end paragraph), so every renderer gets the same zero-height
paragraph. The paginated output also flags it `data-section-mark`, and the paginator flows a flagged
mark ahead of an explicit page break that directly precedes it, which keeps it on the break's page.
A paragraph with a list number has content and keeps its line. Two cases are unmeasured and keep
their line: a mark directly after a block-level content control, and a mark after another
section's mark when its own section is continuous. The one-twip box is 0.04 pt more than Word.

The two-column rows exposed a separate PDF export fault. The export replaces each line with vector
text and fixes the paragraph's height, so the box no longer holds lines and a balanced column
container can split it between the columns when it rebalances. A section whose columns hold one
line therefore sent the next section's first line 7.04 pt down instead of one line. Before the
change, the empty mark's own line filled the second column and hid this. Vector paragraphs in
columns now set `break-inside: avoid` (`npm/src/word-text.ts`); the vectoriser already skips
paragraphs that were split across columns.

## Word condenses justified lines in every paragraph structure (#1550)

Word 2024 measured with `Range.Information` line positions, one hidden instance per batch, on
copies of the issue's generator output with Liberation Serif renamed to its metric twin Times New
Roman. Every paragraph holds the same 12pt justified text in a 468pt column at compatibility
mode 15; at natural spacing its first line overflows by about 3pt.

| Fixture | Word line 1 ends | Docxodus before | Docxodus after |
| --- | --- | --- | --- |
| `plain.docx` | `pier as` | `pier as` | `pier as` |
| `bold-elsewhere`, `table-elsewhere`, `list-elsewhere`, `link-elsewhere` | `pier as` | `pier as` | `pier as` |
| `no-explicit-line-spacing.docx` (no `w:spacing` anywhere) | `pier as` | `pier` | `pier as` |
| `bold-same-paragraph.docx` (` harb` bold) | `pier` | `pier` | `pier` |
| first `the` bold in the paragraph | `pier as` | `pier` | `pier as` |
| ` harb` inside a hyperlink | `pier as` | `pier` | `pier as` |
| numbered item, empty marker, no indent | `pier as` | `pier` | `pier as` |
| numbered item `1.`, 0.5in hanging indent | `northern` | `our` | `northern` |
| fixed 468pt cell, zero cell margins | `pier as` | `pier` | `pier as` |
| fixed 468pt cell, default 0.075in cell margins | `pier` | `northern` | `pier` |
| left-aligned controls (plain, bold, list `1.`, cell margins) | `pier`, `pier`, `our`, `northern` | same | same |
| compatibility mode 14 controls (plain, bold, no spacing) | `pier` | `pier` | `pier` |

The issue expected `pier as` for `bold-same-paragraph.docx`, but Word breaks after `pier`: the bold
` harb` adds 3.35pt, so condensing 474.51pt into 468pt costs more strain (2 × 6.51 / 48pt of gaps = 0.271) than
expanding the 461.51pt line without `as` (6.49 / 45 = 0.144). That is the same least-strain rule
`fitWordLines` already uses for plain text, applied to each run's own font. Bolding a narrow word
(`the`, +0.6pt) keeps the condensed `pier as` line, as Word shows.

The `w:wpJustification` condensing limit is the MS-OE376 selection band, not a gap budget. In Courier
New 12pt (7.2pt cells, 65 cells to the column) with mode 14 and the option set, Word keeps a 66- or
67-cell first line (482.4pt, within 468 × (1 + 281/7200) = 486.27pt) and wraps a 68- or 69-cell line,
with 10 gaps and with only 2. Without the option, the 66-cell line wraps. Docxodus matches all nine
fixtures.

Paragraphs the precision fitter does not own (mixed runs, links, list items, unscaled cells and
paragraphs that state no line spacing) now run the same line selector over every run's measured
advances. When Word condenses a line, only that
line's ordinary spaces narrow, by the overflow the browser measures for it; HTML still lays out and
paints the paragraph. Public PDF regressions pin each placement with its left-aligned and mode-14
controls.

Word chooses these lines per paragraph, from the paragraph's own words and band. Nothing about the
rest of the document, or about how a word is marked, takes a paragraph out of the rule. The same text
and column, with a few more of the things a contract holds:

| Justified paragraph, mode 15 | The rule's line 1 | LibreOffice 24.2 | Docxodus before | After |
| --- | --- | --- | --- | --- |
| A picture or shape anywhere in the document | `pier as` | `pier as` | `pier` | `pier as` |
| Curly quotation marks, a dash or an ellipsis in it | `pier as` | `pier as` | `pier` | `pier as` |
| A tracked change, a comment, a note reference, capitals or letter spacing in it | `pier as` | `pier as` | `pier` | `pier as` |
| The number and its tab typed as text, 0.5in hanging indent | `northern` | `northern` | `our` | `northern` |
| In a section of two columns, or in a footnote | as in the body | as in the body | not condensed | as in the body |

A line can also end inside a word, after a hyphen or a dash. The pieces of such a word are separate
words without a gap between them, so a break there costs what its line's gaps cost. The browser's own
line breaker says where those places are: it breaks after a slash too, where Word does not.

## Line grids: at-least lines, running stories and tracked changes (#1551)

Measured from Word 2024's own PDF export (`ExportAsFixedFormat`, the final view and the inline
markup view), with 12pt Times New Roman, single spacing and zero paragraph spacing in
`w:pPrDefault`, compatibility mode 15, Letter, one-inch margins and `w:header`/`w:footer` of 720.
Running stories hold three one-line paragraphs over a five-line body; other bodies have 120 lines.
Columns are line step / lines on page 1 / pages; Docxodus is its own PDF export.

| Case | Word 2024 | Docxodus before | After |
| --- | --- | --- | --- |
| Header lines, single, on an 18pt `lines` grid, or no grid | 13.8pt | same | same |
| Header lines, 1.5 lines / `atLeast` 15pt, 18pt grid | 20.7pt / 15pt | same | same |
| Header `w:beforeLines="100"`, on an 18pt grid, a 12pt grid or none | 12pt before | same | same |
| Footer lines, single / `w:beforeLines="100"`, 18pt grid | 13.8pt / 12pt before | same | same |
| Body `atLeast` 12pt or 15pt, 18pt grid | 18pt / 36 / 4 | 13.8pt / 46 / 3; 15pt / 43 / 3 | 18pt / 36 / 4 |
| Body `atLeast` 20pt, 18pt grid; `atLeast` 15pt, no grid | 20pt / 32 / 4; 15pt / 43 / 3 | same | same |
| Document with a tracked insertion, 18pt grid, single (markup view) | 18pt / 36 / 4 | 13.8pt / 46 / 3 | 18pt / 36 / 4 |
| Same, `w:beforeLines="100"` / `atLeast` 15pt (markup view) | 36pt / 18 / 7; 18pt / 36 / 4 | 25.8pt / 25 / 5; 15pt / 43 / 3 | as Word |

Word lays out the final and markup views of the tracked documents identically. So:

- Header and footer lines never snap to the section's grid, and a line of `w:beforeLines` or
  `w:afterLines` there is 12pt, as in a body without a grid.
- Tracked changes don't take a document off its grid.
- An `atLeast` value no taller than the pitch never wins `max(whole grid lines, value)`: the line
  is a single-spaced grid line.

`Docxodus/Internal/ParagraphLineGrid.cs` stamps the section's pitch on body paragraphs only, also
when the document has tracked changes (the stamp survives revision acceptance), and
`applyParagraphLineGrids` in `npm/src/line-metrics.ts` sizes the lines. At-least lines and
paragraphs that show a revision are covered in the next subsection.

### At-least lines above the pitch, and paragraphs that show a revision

Same setup and 120 one-line paragraphs. A revised paragraph shows an insertion (`Item n on the seed `
followed by an inserted `order form.`) or a deletion (the whole line followed by a deleted
` Removed.`), in every paragraph. "Markup" is Word's inline markup view and the export's markup
review profile; each revised document printed identically in Word's final view. A baseline is page
1's first one, from the PDF.

| Case | Word 2024 | Docxodus before | After |
| --- | --- | --- | --- |
| 24pt text, `atLeast` 30pt, 18pt grid | 36pt / 18 / 7 | 30pt / 21 / 6 | 36pt / 18 / 7 |
| 24pt text, single or `atLeast` 15pt, 18pt grid | 36pt / 18 / 7, baseline 98.66pt as for 30pt | 36pt / 18 / 7 | same |
| 24pt text, `atLeast` 40pt, 18pt grid; `atLeast` 30pt, no grid | 40pt / 16 / 8; 30pt / 21 / 6 | same | same |
| 12pt text, `atLeast` 20pt / 30pt, 18pt grid | 20pt / 32 / 4; 30pt / 21 / 6 | same | same |
| A revision in every paragraph, single, 18pt grid (markup) | 18pt / 36 / 4 | 13.8pt / 46 / 3 | 18pt / 36 / 4 |
| Same with `atLeast` 15pt / 1.5 lines (markup) | 18pt / 36 / 4; 27pt / 24 / 5 | 15pt / 43 / 3; 20.7pt / 31 / 4 | as Word |
| 24pt text, `atLeast` 30pt, an insertion in every paragraph, 18pt grid (markup) | 36pt / 18 / 7 | 30pt / 21 / 6 | 36pt / 18 / 7 |
| No grid, a deletion in every paragraph (markup): `atLeast` 20pt; 24pt text, `atLeast` 15pt | 20pt / 32 / 4, baseline 89.42pt; 27.6pt / 23 / 6 | 20pt, baseline 85.5pt (final view 89.25pt); 15pt / 42 / 3, lines overlapping | as the final view: 89.25pt; 27.6pt / 23 / 6 |
| No grid, 10pt text, `atLeast` 13pt, an insertion in every paragraph (markup) | 13pt / 49 / 3 | 11.5pt / 56 / 3 | 13pt / 49 / 3 |
| A bold word in every paragraph, single, 18pt grid; no grid | 18pt / 36 / 4; 13.8pt / 46 / 3 | 13.8pt / 46 / 3 | same |

So:

- An `atLeast` line is `max(ceil(natural / pitch) × pitch, value)` above the pitch too, and the value
  is not rounded to grid lines: 20pt and 30pt for 12pt text, 40pt for 24pt text.
- Where the grid lines win, the line is a single-spaced grid line: 24pt text with `atLeast` 30pt
  has its first baseline where single spacing puts it.
- Where the value wins, its surplus over the grid lines goes above them: 12pt text with `atLeast`
  20pt has its first baseline at 87.26pt, 2pt below the single-spaced grid line's 85.34pt.
- Showing an insertion or a deletion changes nothing in a line, on a grid or off it.

The converter now puts every `atLeast` line on the grid and keeps the line height it already set for
the minimum (14pt and up), so flow HTML, which never applies the grid, shows the minimum. #1681 had
dropped that line height for minimums between 14pt and the pitch, which flow output then showed at
the natural 13.8pt. In the paginated pass, `applyUnroundedNormalLineHeights` measures the natural
height of the text under such a line too but leaves the minimum in place, and
`applyParagraphLineGrids` replaces it with the grid lines when they are taller, setting the
paragraph's strut back to its natural height. A line whose minimum is taller keeps it, and the
mixed-line, minimum and baseline passes treat it as a line without a grid. So does a line the grid
pass cannot measure (a bold word), which therefore keeps its minimum without a special case.
`uniformParagraphRuns` admits a tracked change's `<ins>` or `<del>` as a structural wrapper, beside
list markers and endnote wrappers. Its runs must share its line height, and the grid pass sizes and
moves only the paragraph's own children, so a wrapper carries its runs once; the minimum and
baseline passes see through it alike. Tested by `HtmlLineGridTests`,
`npm/tests/export-line-grid.spec.ts` and `npm/tests/pagination-line-grid.spec.ts`.

### Runs that differ in font, size or weight, and where the text sits

Same setup, 120 one-line paragraphs of `Item n on the seed order form.` with `seed` styled in every
paragraph as the row says, on an 18pt grid unless it says otherwise. Columns are line step / lines on
page 1 / pages, then page 1's first baseline. Docxodus is its PDF export, before and after this change.

| Case | Word 2024 | Docxodus before | After |
| --- | --- | --- | --- |
| Bold word, single; no grid | 18 / 36 / 4, 85.34; 13.8 / 46 / 3, 83.18 | 13.8 / 46 / 3, 83.25; same | 18 / 36 / 4, 85.5; same |
| Arial word; 10pt word | 18 / 36 / 4, 85.34 | 13.8 / 46 / 3 | 18 / 36 / 4, 85.34; 85.31 |
| 14pt word; no grid | 18 / 36 / 4, 86.06; 16.1 / 40 / 3, 85.1 | 16.1 / 40 / 3, 84.75; same | 18 / 36 / 4, 86.03; same |
| 18pt word | 36 / 18 / 7, 96.5 | 20.7 / 31 / 4 | 36 / 18 / 7, 96.46 |
| 24pt word, on an 18pt or a 12pt grid; no grid | 36 / 18 / 7, 98.66; 27.6 / 23 / 6, 94.46 | 27.6 / 23 / 6; same | 36 / 18 / 7, 98.61; same |
| Bold word, 1.15 / 1.5 lines | 20.7 / 31 / 4, 86.66; 27 / 24 / 5, 89.78 | 15.87 / 40 / 3; 20.7 / 31 / 4 | as Word, 87.0; 90.0 |
| 24pt word, 1.5 lines; no grid | 36 / 18 / 7, 98.66; 41.4 / 15 / 8 | 45 / 14 / 9; same | 36 / 18 / 7, 98.61; same |
| Bold word, `atLeast` 15pt / 20pt | 18 / 36 / 4, 85.34; 20 / 32 / 4, 87.26 | 15 / 43 / 3; 20 / 32 / 4, 85.5 | as Word, 85.5; 87.0 |
| 24pt word, `atLeast` 30pt / 40pt | 36 / 18 / 7, 98.66; 40 / 16 / 8, 102.62 | 30 / 21 / 6; 40 / 16 / 8, 106.82 | as Word, 98.61; 102.61 |
| 14pt word, `atLeast` 20pt; no grid | 20 / 32 / 4, 88.1; 20, 89.06 | 20, 88.97 | 20, 88.02; same |
| Four wrapped lines, a 24pt word on the first | 36, 18, 18, 18; 28 / 5 | 27.6 each; 22 / 6 | as Word |
| Three lines split by `w:br`, a 24pt word on the second | 18, 36, 18; 27 / 5 | 27.6 each; 21 / 6 | as Word |
| 24pt word, 645pt / 643pt body (bottom margin 75pt / 77pt): lines on page 1 / pages | 18 / 7; 17 / 8 | 23 / 6 | as Word |
| Bold word, 0.8 lines; 10pt text, `atLeast` 13pt, 12pt grid | 18 / 36 / 4; 13 / 49 / 3 | 13.8 / 46 / 3; 11.5 / 56 / 3 | as Word |
| Bold word, no grid: `atLeast` 20pt; 10pt text, `atLeast` 13pt; 24pt text, `atLeast` 15pt | 20, 89.42; 13 / 49 / 3; 27.6 / 23 / 6 | 20, 85.5; 11.5 / 56 / 3; 15 / 42 / 3, lines overlapping | 20, 89.25; as Word |

And the text of uniform lines (12pt unless the row says otherwise; first baseline, Word / before / after):
single without a grid 83.18 / 83.2 / 83.2; 18pt grid 85.34 / 83.2 / 85.3; 15pt grid 83.78 / 83.2 /
83.8; 30pt grid 91.34 / 83.2 / 91.3; 12pt grid (24pt lines), single or double 88.34 / 83.2 / 88.3;
1.5 lines on an 18pt grid 89.78 / 83.2 / 89.8; 10pt text on an 18pt grid 84.62 / 81.33 / 84.59 (81.38
without a grid); 24pt text 98.66 / 94.41 / 98.6 (94.46 without a grid); `atLeast` 20pt on an 18pt
grid 87.26 / 89.25 / 87.0 (89.42 without a grid); 10pt text, `atLeast` 13pt on a 12pt grid 82.58 /
82.5 / 82.5 (82.82 without a grid). The steps and page counts of these lines were already Word's.

So, for every line on a grid, with N its text's largest ascent plus largest descent:

- The line is `max(G, minimum)` with `G = max(ceil(N / pitch), multiple) × pitch`, worked out for
  each visual line: a wrapped paragraph's lines differ, and a bold or larger word is no exception.
- Its baseline is `(height − G) + (G − N) / 2` below where an unspaced line of the same text puts
  it: the text is centred in its grid lines and a winning minimum's excess goes above them. Every
  row above agrees to within the 0.12pt step of Word's PDF coordinates.
- A page's last line needs only its text, so the lower `(G − N) / 2` of it may pass the bottom
  margin, for mixed text as for uniform.

`applyParagraphLineGrids` in `npm/src/line-metrics.ts` sizes a paragraph as one uniform line
when every run lays out as its paragraph's font does. `uniformParagraphRuns` compared the runs'
family, size, style, weight and stretch; it now takes a face whose canvas ascent and descent match
the paragraph's at the same size and stretch (`sameLineFace`), so a bold or italic word keeps its
paragraph uniform. That also lets the at-least minimum pass and the baseline pass take such a
paragraph off the grid, which they had skipped. Runs whose metrics differ go to
`prepareMixedLineHeights`, the per-visual-line pass of #1565, which had skipped every grid paragraph
without a minimum and sized the rest without the grid. Both passes now apply one rule,
`gridLineHeight`. The mixed pass gives each line's strut that height and places the text centred
in its grid lines; a `grid` strut records its grid lines' height (`data-docx-line-grid`), from
which the paginator reads the half below the text that may pass the bottom margin, and the export's
clipping check no longer counts a strut, which paints nothing.

For uniform lines, the grid pass no longer lifts the runs to the top of their line box (the
treatment of an automatic multiple, whose surplus Word puts below the text); a run's taller line
box centres its text as Word does. Three places that place text from font metrics rather than from
the laid-out box add the same offset, `gridTextOffset`: the export's vector text, its contour
wrapping and the baseline pass. The baseline pass also moves a uniform line whose minimum beats its
grid lines up by half their surplus. Tested by `npm/tests/pagination-line-grid.spec.ts`,
`npm/tests/mixed-line-metrics.spec.ts` and `npm/tests/export-line-grid.spec.ts`.

What this left different from Word is covered in the next subsection.

### Lines split by `w:br`, multiples below one, and the editor's baselines

Same setup. Unless the row says otherwise, 40 paragraphs of three lines split by `w:br`
(`Para n first line`, `Para n middle Big line`, `Para n last line`, each break in a run of its own),
on an 18pt grid. Columns are line step / lines on page 1 / pages, then page 1's first baseline;
Docxodus is its PDF export, before (`main` at 0dfb5eae) and after this change.

| Case | Word 2024 | Docxodus before | After |
| --- | --- | --- | --- |
| Single; no grid | 18 / 36 / 4, 85.34; 13.8 / 45 / 3, 83.18 | 13.8 / 45 / 3, 83.25; same | 18 / 36 / 4, 85.5; same |
| Bold `Big`; break inside the text's run; hanging indent; two wrapped lines and a break | 18 / 36 / 4 | 13.8 / 45 / 3 | 18 / 36 / 4 |
| 1.15 / 1.5 / 0.8 lines | 20.7 / 30 / 4, 86.66; 27 / 24 / 5, 89.78; 18 / 36 / 4 | 15.87 / 39 / 4; 20.7 / 30 / 4; 13.8 / 45 / 3 | as Word, 87.0; 90.0; 85.5 |
| 12pt grid; 24pt text, and without a grid | 24 / 27 / 5, 88.34; 36 / 18 / 7, 98.66; 27.6 / 21 / 6 | 13.8 / 45 / 3; 27.6 / 21 / 6; same | as Word, 88.5; 98.25; same |
| `atLeast` 15pt; no grid | 18 / 36 / 4, 85.34; 15 / 42 / 3, 84.38 | 15 / 42 / 3, 83.25; same, 83.25 | 18 / 36 / 4, 85.5; 15 / 42 / 3, 84.75 |
| `atLeast` 20pt, also with bold `Big`; no grid | 20 / 30 / 4, 87.26; 20 / 30 / 4, 89.42 | 20 / 30 / 4, 85.5; 85.5 | 87.0; 89.25 |
| Two breaks in a row (an empty middle line), single / `atLeast` 20pt; no grid | 18 / 20pt each line, 24 labels a page, 85.34 / 87.26; 13.8 | 13.8; 20, 85.5; same | as Word, 85.5 / 87.0; same |
| A break at the end of the paragraph, single / 1.5 lines; no grid | 18 / 27pt each line, the break's line too; 13.8 | 13.8; 20.7; same | as Word; same |
| A 24pt word at 0.8 lines, one line a paragraph (120); no grid | 36 / 18 / 7, 98.66; 22.08 / 29 / 5, 89.9 | 28.5 / 22 / 6, 94.5; same | 36 / 18 / 7, 98.61; unchanged |
| A 24pt `Big` at 0.8 lines | 18, 36, 18; 27 / 5 | 28.5 each; 21 / 6 | 18, 36, 18; 27 / 5 |

And with the text's own size, an at-least minimum the passes recover below 14pt or replace with the
natural height, and paragraphs of five lines (24 paragraphs), all split by `w:br` the same way:

| Case | Word 2024 | Docxodus before | After |
| --- | --- | --- | --- |
| 24pt text, `atLeast` 30pt / 40pt; 30pt without a grid | 36 / 18 / 7, 98.66; 40 / 15 / 8, 102.62; 30 / 21 / 6, 96.86 | 30 / 21 / 6; 40 / 15 / 8, 99.75; 30 / 21 / 6, 95.25 | as Word, 98.25; 102.75; 96.75 |
| 10pt text, `atLeast` 13pt, on a 12pt grid or none | 13 / 48 / 3, 82.58; 82.82 | 11.5 / 54 / 3, 81.0 | 13 / 48 / 3, 82.5 |
| 24pt text, `atLeast` 15pt, no grid | 27.6 / 21 / 6, 94.46 | 15 / 42 / 3, lines overlapping | 27.6 / 21 / 6, 94.5 |
| Five lines a paragraph: 18pt grid; `w:widowControl w:val="0"`; no grid | 18 / 35 / 4; 18 / 36 / 4; 13.8 / 45 / 3 | 13.8 / 45 / 3; 13.8 / 46 / 3; same | as Word |

So:

- A line that a `w:br` ends is a grid line like a wrapped one, whatever spacing it has: whole grid
  lines, centred text, and an at-least minimum's surplus above the grid lines. An empty line made
  by two breaks, and the line after a break that ends a paragraph, take one grid line as well.
- On a grid, a multiple below one is single spacing, for mixed sizes as for uniform text:
  `max(ceil(N / pitch), multiple) × pitch` never takes the multiple when it is below one.
- Word keeps widow and orphan control on for these documents, which declare none: three-line
  paragraphs are never split, and five-line ones put 35 lines on a page of 36 grid lines
  (`w:widowControl w:val="0"` gives 36). Docxodus agrees.

`applyParagraphLineGrids` in `npm/src/line-metrics.ts` already sized every line of a uniform paragraph,
wrapped or not, through each run's line height, which CSS applies to every line box the run spans.
It skipped a paragraph with a break only because `uniformParagraphRuns` refused a run holding an
element other than a condensed line, and the converter keeps a `w:br` inside its run: the `<br>`, a
left-to-right mark that holds the next line's font, and in a paragraph with tabs an empty span with
the next line's offset. `isBreakPiece`, which the mixed pass already used for the same pieces, now
lets `uniformParagraphRuns` accept them, so the grid pass sizes these runs like any other. The mark
also made two passes treat the paragraph as text beyond Latin, which they skip because a fallback
font changes its metrics: the at-least minimum pass and the baseline pass's at-least branch. The mark
is never drawn, so `BEYOND_LATIN` no longer counts it, and those passes now take a broken paragraph
as they take a wrapped one, off the grid too (the second table). `prepareMixedLineHeights` skipped every
multiple below one; it now skips one only off the grid, and accepts the converter's lift of such a
multiple, which is none. Off the grid Word shortens a mixed line below one from above its text, which
the strut model does not do, so that case stays with the converter. Tested by
`npm/tests/pagination-line-grid.spec.ts`, `npm/tests/mixed-line-metrics.spec.ts` and
`npm/tests/export-line-grid.spec.ts`.

The editor's paginated view keeps Chromium's baselines, on purpose since #1151: it does not run
`alignBaselinesToWord`, which moves each run's glyphs with relative positioning, because Chromium puts
some edited content outside the moved runs. In a contenteditable paragraph whose runs are moved,
selecting everything and typing replaces every run with a bare text node, and pasting over a run
inserts bare text and elements in the paragraph itself (`document.execCommand` in Chromium); typing
inside a run, at its end, or after deleting a run stays inside a moved run. Such content would sit on
the unmoved baseline beside moved runs until the block commits and is re-rendered. What the editor
shows is that pass's whole correction, not a grid case: its text is 0.5 to 0.7pt above Word's on
ordinary lines (Chromium's pixel rounding, #942), 1.8pt above on a 20pt at-least line on an 18pt
grid (13.50pt below the line's top, where the viewer puts it at 15.29pt and Word at 15.26pt), and
3.9pt above on a 20pt at-least line without a grid. An earlier note here called the grid case about
2pt low; it is high. The viewer and the PDF export place all of these as Word does.

Still different from Word:

- The editor's baselines, above, by design.
- Off a grid, mixed sizes with an automatic multiple below one: a 24pt word at 0.8 lines prints
  22.08pt / 29 / 5 in Word, its text raised into the shortened line, and 28.5pt / 22 / 6 in Docxodus.

## Word kerns and ligates only on request (#1562)

Word 2024 measured with `Range.Information` line positions on the issue's generator output, with
Liberation Serif renamed to Times New Roman. The 12pt left-aligned paragraph sits in a 468pt column;
through `Water` it is 471.15pt unkerned, so `Water` fits only when `We`, `Wa`, `Va` and the other
pairs are kerned.

| Fixture | Word line 1 ends | Docxodus before | Docxodus after |
| --- | --- | --- | --- |
| `plain.docx`, `bold-elsewhere.docx` | `Where` | `Where` | `Where` |
| bold `Tawny` in the same paragraph, no `w:kern` | `Where` | `Water` | `Where` |
| `w:kern w:val="28"` (14pt) on 12pt text | `Where` | `Where` | `Where` |
| `w:kern w:val="25"` (12.5pt) | `Where` | `Where` | `Where` |
| `w:kern w:val="24"` (12pt) | `Water` | `Water` | `Water` |
| `w:kern w:val="2"` in the run, defaults or a paragraph style | `Water` | `Water` | `Water` |
| `w:kern w:val="2"` with bold `Tawny` in the same paragraph | `Water` | `Water` | `Water` |
| `w:kern w:val="0"` in the run, also over `w:kern w:val="2"` defaults | `Where` | `Water` | `Where` |
| justified, no `w:kern` | `Water` | `Water` | `Water` |

ECMA-376 17.3.2.19 makes `w:val` the smallest kerned size, which would read `0` as every size.
Word instead treats `0` as kerning off, the value it writes to cancel inherited kerning. The
justified row keeps `Water` because modern justification condenses the 3.15pt overflow.

Ligatures were compared on the issue's Calibri `ligature-*.docx` line with `Range.Information`
x positions (0.5pt resolution). Without `w14:ligatures`, the plain and bold-elsewhere copies are
identical: `staff` spans 72–92pt and the `ffi` of `office` starts at 100.5, 103.5 and 107pt. With
`w14:ligatures w14:val="standard"` the same characters sit at 72–91.5pt and 100, 103 and 106pt, and
`all` narrows further (`st` begins 0.5pt earlier). Word forms no ligatures by default.

The converter's layout stylesheet now sets `font-kerning: none` and `font-variant-ligatures: none`
on `body`. A run whose resolved `w:kern` is positive and no larger than its size gets
`font-kerning: normal`; a `w14:ligatures` value maps each named set to its OpenType feature
(`standard` liga, `contextual` clig, `historical` hlig, `discretional` dlig) in
`font-feature-settings`. Every rendering path, flow HTML as well as the paginated export, inherits
the same rule, so it no longer depends on which renderer owns a paragraph. The export's text fitter
measures with the same kerning and ligatures (canvas `textRendering: optimizeSpeed` disables
ligatures without touching kerning, matching the DOM); runs that request specific ligature features
keep the browser's own line layout.

## A tracked math object is one revision, decided by its control character (#1189)

Word tracks the insertion or deletion of a math object (fraction, radical, delimiter, …) with a
mark on the object's control character, `m:ctrlPr`, inside the object's property set. A control
character that was inserted and later deleted nests the deletion in the insertion, which is the
only nesting `CT_MathCtrlIns` allows:

```xml
<m:f>
  <m:fPr><m:ctrlPr>
    <w:ins w:id="10" w:author="A" w:date="…"><w:del w:id="16" w:author="B" w:date="…"><w:rPr/></w:del></w:ins>
  </m:ctrlPr></m:fPr>
  <m:num><m:r><w:ins w:id="11" w:author="A" w:date="…"><w:rPr/><m:t>1</m:t></w:ins></m:r></m:num>
  <m:den><m:r><w:ins w:id="12" w:author="A" w:date="…"><w:rPr/><m:t>2</m:t></w:ins></m:r></m:den>
</m:f>
```

Measured in desktop Word 2024 (16.0 build 20326, Windows 11) through the object model: the
document `A=` + fraction + `+B` was opened, `Document.Revisions` listed, the operation applied
(`Revisions.AcceptAll`, `RejectAll`, or `Accept`/`Reject` on one revision) and the result read
from `Document.Content.WordOpenXML`.

| Control mark | Text inside the object | Word lists | Accept All | Reject All |
| --- | --- | --- | --- | --- |
| `w:del` | deleted (`w:del`) | 1 deletion, text `1 2` | object removed | object kept, unmarked |
| `w:del` | unmarked | 1 deletion, text `1 2` | object removed with its text | object kept |
| `w:ins` | inserted (`w:ins`) | 1 insertion | object kept, unmarked | object removed |
| `w:ins` | unmarked | 1 insertion | object kept | object removed with its text |
| `w:ins > w:del` | inserted, unmarked, or inserted and deleted | 1 deletion + 1 insertion | object removed | object removed |
| none | deleted | 1 deletion per run | empty `m:num`/`m:den`, object kept | object kept |

Resolving one revision of the inserted-then-deleted object:

| Operation | Result in Word |
| --- | --- |
| accept the deletion | object removed; the insertion is gone with it |
| reject the deletion | object kept, still an insertion (`m:ctrlPr > w:ins`) |
| accept the insertion | object kept, still a deletion; the text's own insertion marks are resolved with it |
| reject the insertion | object removed |

So the control mark alone decides whether the object exists, and the object takes its text with
it whatever marks that text carries. Word also rewrites a run-level wrapper around `m:r`
(`<w:ins><m:r>…`) to its own spelling, the mark inside the run (`<m:r><w:ins><w:rPr/><m:t>…`).

**Docxodus before #1189.** `RevisionProcessor.AcceptRevisions` looked for `w:del` only directly
under `m:ctrlPr`, so it kept an inserted-then-deleted object (with an empty `m:ctrlPr`).
`DocxSession` listed that shape as `unsupported_math_control_payload`, which made
`AcceptAllRevisions` and `RejectAllRevisions` refuse the whole document, and it refused a control
mark whose text was not marked the same way (`unrevised_math_control_payload`), a shape Word
resolves.

**Now.** `RevisionOps.MathControlMarks` names the marks a control character carries, the mark
itself and the deletion nested in it. The session lists each as a revision of the object and
resolves it as the table above; `RevisionProcessor` uses the same definition to find the
deletion. The text-marking guard is removed. A mark holding anything else (for example
`w:ins > w:ins`) still fails closed as `unsupported_math_control_payload`. Tests:
`DS45533`, `DS45534`, `DS45547`, `DS45548` in `DocxSessionStructuralRevisionTests`.

One difference remains in the listing only: when the text inside an inserted-then-deleted object
carries its own nested insert-and-delete marks, the session lists those text deletions as
further revisions, where Word shows two for the whole object. Accept All and Reject All agree
with Word.

The same captures confirm the inline custom XML envelopes from the issue: Word 2024 strips
`w:customXml` and its `w:customXmlInsRange*`/`w:customXmlDelRange*` markers on open and keeps
the content's own `w:ins`/`w:del`, so its accept and reject results have the same text as
Docxodus, which keeps the `w:customXml` wrapper around surviving content.

## Text after a line break starts at the left indent (#1654)

A line break (`w:br`) starts a new line of the same paragraph, and Word 2024 places that line at
the paragraph's left indent like any wrapped line. The first-line or hanging indent applies only
to the paragraph's first line.

```xml
<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
  <w:r><w:t>Aster01a</w:t></w:r><w:r><w:br/></w:r><w:r><w:t>Aster01b</w:t></w:r></w:p>
```

Measured from Word 2024's PDF (Times New Roman 12pt, 72pt page margin, the level indented
`w:left="720" w:hanging="360"`), x of the first line's text and of the text after the break:

| Paragraph | Word: first line | Word: after the break | Docxodus before | Docxodus now |
| --- | ---: | ---: | ---: | ---: |
| numbered item (`left` 720, `hanging` 360) | 108 | 108 | 126 | 108 |
| the same item, a tab after the break's text | 108 | 108, tab to 180 | 126 | 108, tab to 180 |
| `left` 720, `hanging` 360, a tab on the first line | 90 | 108 | 126 | 108 |
| `firstLine` 1417, a tab on the first line | 144 | 72 | 142.85 | 72 |
| `left` 720 / `hanging` / `firstLine`, no tab | per indent | left indent | left indent | left indent |

The paragraph's CSS already gives this: `margin-left` is the left indent and `text-indent` the
first-line offset, which CSS applies to the first line only. The extra offset came from the tab
layout pass (`CalculateSpanWidthTransform`), which runs only for paragraphs containing a tab. It
stamped each `w:br` with the first line's start position, and `ProcessBreak` wrote that as the
left margin of an empty span after the `<br>`. Paragraphs without a tab never had the span, which
is why only list items and tabbed paragraphs were affected. Both halves are removed; nothing else
read the value.

## A picture bullet is three linked pieces, and Word refuses a list missing any (#1700)

A list level can draw a picture instead of a character. The level names a bullet by id, the bullet
is defined once in the same numbering part, and the bullet's shape names its image through the
numbering part's own relationships:

```xml
<!-- word/numbering.xml -->
<w:numPicBullet w:numPicBulletId="0"><w:pict>
  <v:shape id="_x0000_i1025" style="width:9pt;height:9pt" o:bullet="t"><v:imagedata r:id="rIdBullet"/></v:shape>
</w:pict></w:numPicBullet>
<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0">
  <w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/><w:lvlPicBulletId w:val="0"/> ...
</w:lvl></w:abstractNum>
<!-- word/_rels/numbering.xml.rels -->
<Relationship Id="rIdBullet" Type=".../image" Target="media/bullet.png"/>
```

Opened in Word 2024 (16.0.20326, Windows) through `Documents.Open` with repair off:

| File | Word | Docxodus |
| --- | --- | --- |
| All three pieces present | Opens; the items draw the picture | Read as a bullet list |
| `w:lvlPicBulletId` with no `w:numPicBullet` of that id (and no image) | "The file appears to be corrupted." (`0x800A16A0`) | Read as a bullet list |
| Redline of a document without lists against one adding this list, before #1700 | "The file appears to be corrupted." | Wrote `w:lvlPicBulletId` only |
| The same redline now | Opens; Accept All keeps two picture-bullet items, Reject All removes them | Writes all three pieces |
| Redline of two unrelated lists that both call their (different) picture bullet `0`, before #1700 | Opens, and draws the original's picture beside the revision's items | Imported level kept `w:lvlPicBulletId` `0`, which is the original's bullet |
| The same redline now | Opens; the revision's items draw the revision's picture, and Accept All and Reject All each leave one list with its own | Second bullet copied as id `1` |

The Open XML SDK validator reports nothing for the dangling reference, so only opening in Word
shows it. Word is strict here in a way it is not for a `w:numId` with no definition, which it
repairs silently. LibreOffice was not available on the machine that made these captures.

**Docxodus.** The comparison builds its output on the original's package and imports the list
definitions the revision adds (`PackageMerge.CopyMissingNumberingFromOneDocToAnother`). It cloned
`w:abstractNum` and `w:num` verbatim, so a level kept its `w:lvlPicBulletId` while the
`w:numPicBullet` and the image stayed behind. Every clone now goes into the destination through
`PackageMerge.NumberingChildImport`, which for each `w:lvlPicBulletId` in the clone (levels of a
definition and levels inside a `w:lvlOverride` alike) copies the bullet once, imports its image
with the same part copier the body's pictures use (`MoveRelatedPartsToDestination`), and rewrites
the reference. A bullet keeps its id when the destination has none under it and otherwise takes
the next free id, because the destination's bullet of that id may be another picture. Word names
the first picture bullet's shape `_x0000_i1025` in every document, so two bullets from two
documents usually share a shape id; Word opens that, but the SDK validator reports the duplicate,
and the import gives the later shape a fresh id (`DrawingIds.RenumberVmlIds`). A level
naming a bullet the source does not define is imported without the reference, so a redline never
carries the shape Word refuses, even when the revised document had it. Tests:
`DocxDiffPictureBulletImportTests`.

Not covered: a list present in both documents whose definition is otherwise identical but whose
bullet id points at a different picture on each side is treated as the same list, and the redline
keeps the original's picture.
## A deleted text box keeps its text ordinary (#1699)

A text box is a story of its own. When Word tracks the deletion of a text box it wraps the run
that anchors the box in `w:del` and leaves the box's content exactly as it was: the text inside
`w:txbxContent` stays `w:t`, in both the DrawingML copy and the VML fallback.

```xml
<w:p>
  <w:r><w:t xml:space="preserve">Maintenance plan for the pump house. </w:t></w:r>
  <w:del w:id="0" w:author="A" w:date="…"><w:r><mc:AlternateContent>
    <mc:Choice Requires="wps">… <wps:txbx><w:txbxContent>
      <w:p><w:r><w:t>Rotate the north filters weekly</w:t></w:r></w:p>
    </w:txbxContent></wps:txbx> …</mc:Choice>
    <mc:Fallback>… <v:textbox><w:txbxContent>
      <w:p><w:r><w:t>Rotate the north filters weekly</w:t></w:r></w:p>
    </w:txbxContent></v:textbox> …</mc:Fallback>
  </mc:AlternateContent></w:r></w:del>
</w:p>
```

That is what desktop Word 2024 (16.0 build 20326, Windows 11) saved after `Shapes(1).Delete()`
with `TrackRevisions` on. The same build was then given three spellings of the box's text inside
the deleted run, each opened with `Documents.Open` and resolved with `Revisions.AcceptAll` and
`Revisions.RejectAll`:

| Text inside the deleted box | Open | Accept All | Reject All |
| --- | --- | --- | --- |
| `w:r > w:t` (Word's own) | opens | box removed | box and its text restored |
| `w:r > w:delText`, no `w:del` in the box | "The file appears to be corrupted." (`0x800A16A0`) | – | – |
| `w:del > w:r > w:delText` in the box | opens | box removed | box and its text restored |

The `w:del` around the anchoring run does not reach into the box, so `w:delText` there is
deleted text with no deletion, and Word refuses the whole file. The third row is what Word
itself saves when the text is deleted inside the box with tracking on
(`Shapes(1).TextFrame.TextRange.Delete()`): the deletion sits in the box's story and its text
is `w:delText`. So the story a deletion sits in decides the spelling. The Open XML SDK validator
reports nothing for it. LibreOffice was not available for this measurement.

**Docxodus before #1699.** Marking a run as deleted renamed every `w:t` and `w:instrText` under
it, text box content included. `DocxDiff`/`DocxCompare` did so for a deleted run and for a
left-document insertion projected as a deletion, and `DocxSession` did so for a deleted paragraph,
block or content-control fill (it already skipped text under a nested revision, but not a text
box). Lowering a move source to a deletion was the only path that left a box alone, and it went
too far the other way: a move source inside a box kept `w:t` when it became a `w:del` there.

**Now.** `RevisionOps.SpellTextAsDeleted` is the one place that gives deleted text its deleted
spelling, used by the comparison renderer and the session. It renames only the text the
deletion owns: not text inside `w:txbxContent`, and not text under a revision nested in the
deleted element. Docxodus writes Word's own shape (the first row) for a deleted box, and the
third row's for a deletion made inside one. Tests:
`DocxDiffDeletedTextBoxTests`, and `DeletingAParagraphWithATextBox_LeavesTheBoxTextOrdinary` in
`DocxSessionTrackedDeleteBlockTests`.
## A Strict-namespace part inside a transitional package (#1702)

A package's conformance class is not all-or-nothing in practice. Word 2024 opens a package whose
relationship types and main document are transitional but whose chart part is written in the
ISO 29500 Strict namespaces, including the relationships namespace on the `r:id` that links the
chart to its embedded workbook:

```xml
<!-- word/charts/chart1.xml, reached through a transitional .../relationships/chart relationship -->
<c:chartSpace xmlns:c="http://purl.oclc.org/ooxml/drawingml/chart"
              xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships">
  <c:chart>…</c:chart>
  <c:externalData r:id="rIdData"><c:autoUpdate val="0"/></c:externalData>
</c:chartSpace>
```

`StrictOoxmlNormalizer` translates a package only when its main document part is Strict, so this
part reaches the comparison with its Strict names. Comparing a text-only document against one that
adds this chart (Word 16.0.20326, Windows; LibreOffice was not available for this check):

| File | Chart relationships and workbook | Word 2024 |
| --- | --- | --- |
| Revised input (Strict chart part) | present | Opens; the inline shape is a chart |
| Docxodus redline before the fix | absent; `c:externalData/@r:id` names no relationship | "The file appears to be corrupted." on `Documents.Open`; Accept All and Reject All cannot run |
| Docxodus redline now | present, namespaces unchanged | Opens; Accept All keeps the chart, Reject All removes it |
| Redline of the same pair with a transitional chart part (control) | present | Opens; same Accept All and Reject All results |

The Strict names are not what Word objects to. The dangling relationship id is: Word refuses a
chart part whose `c:externalData/@r:id` resolves to nothing, and the Open XML SDK validator
reports nothing for it.

`PackageMerge.MoveRelatedPartsToDestination` imports the parts a cloned element depends on by
following its relationship attributes, recursively through each imported XML part.
`IrDrawingGraphHasher` hashes a drawing through the same edges, which is how a change in a chart
or its workbook is detected. Each kept its own list of the nine attribute names, in the
transitional namespace only, so the import stopped at the Strict chart part and the hash never
saw its workbook: an inserted chart arrived without its relationships, and a changed workbook
behind an unchanged chart was no change at all. `PackageMerge.RelationshipAttributeNames` now
holds each name in both namespaces and the hasher reads it. The imported part keeps its Strict
names; only its relationship ids are rewritten.

`DocumentBuilder` finds relationships by transitional element name (`RelationshipMarkup`,
`CopyChartObjects`) and is not covered by this.

Tests: `IrDrawingGraphTests.Compare_InsertedChart_ArrivesWithItsEmbeddedWorkbook`,
`Compare_ChartEmbeddedWorkbookChange_AcceptRejectUseLiveRightLeftBytes` and
`Read_ChartEmbeddedWorkbookChange_FlipsDrawingIdentity`, each for a transitional and a Strict
chart part.

## A footnote or endnote is cited by exactly one reference (#1701)

Word refuses to open a document in which two `w:footnoteReference` elements (or two
`w:endnoteReference` elements) carry the same `w:id`, whether or not either is tracked. The schema
allows it and the Open XML SDK validator reports nothing.

```xml
<!-- word/document.xml: both references name note 1 -->
<w:p>
  <w:del w:id="901" w:author="Reviewer" w:date="…"><w:r><w:footnoteReference w:id="1"/></w:r></w:del>
  <w:ins w:id="902" w:author="Reviewer" w:date="…"><w:r><w:footnoteReference w:id="1"/></w:r></w:ins>
</w:p>
<!-- word/footnotes.xml -->
<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Records kept by the county office.</w:t></w:r></w:p></w:footnote>
```

Measured in desktop Word 2024 (16.0 build 20326, Windows 11) through `Documents.Open`, then
`AcceptAllRevisions` / `RejectAllRevisions` on a fresh read-only open, reading `Content.Text` and
each `Footnotes(i).Range.Text`. LibreOffice was not measured.

| Document | Word 2024 | Docxodus |
| --- | --- | --- |
| Two untracked references to note 1 | "The file appears to be corrupted." | Reads it; a note cited twice corresponds once |
| A deleted and an inserted reference to note 1, definition untouched (above) | "The file appears to be corrupted." | — |
| Two deleted references to note 1 | "The file appears to be corrupted." | — |
| A redline whose deleted citations reuse the inserted citations' ids, each pair sharing one definition that holds both notes' text (what `57f5d346` wrote for two replaced paragraphs) | "The file appears to be corrupted." | Wrote it before the fix; `AcceptRevisions` and `RejectRevisions` both resolved it correctly |
| Four citations with four ids: inserted citations name wholly inserted notes, deleted citations wholly deleted notes | Opens; Accept All gives the revised paragraphs and notes, Reject All the original's | Writes this now |
| A kept citation whose definition holds an inserted and a deleted `w:footnoteRef` run, one before each version of a rewritten note | Opens; each resolution leaves one mark | Writes this for a rewritten note whose citation is kept (unchanged) |
| A moved paragraph: `w:moveFrom` citation naming a deleted note, `w:moveTo` citation naming an inserted copy | Opens; citations and notes resolve correctly | Writes this (unchanged) |

So the constraint is on references, not on revisions: resolving the redline would have left one
reference per note, but Word checks the file as stored. A comparison therefore has to decide, for
every pair of notes, whether the redline writes one citation for both or one for each, and it can
only merge the two notes into one definition in the first case.

**Analysis.** `IrEditScriptBuilder.AlignNoteReferences` paired notes in three passes: the notes
behind references the body diff keeps (#865), then leftover notes with equal content, then the
remaining leftovers by text similarity, pairing a lone leftover on each side whatever its text. A
note paired by the last two passes has, by construction, a citation the body does not keep: the
original's sits in deleted or moved-from text and the revision's in inserted or moved-to text, and
both are written. The renderer gives a paired note one definition under the revised id, and both
documents usually number their notes from 1, so the two citations ended up with one id. The
content passes could never produce a correct pairing; where they appeared to help, they were
covering for kept references that `KeptNoteReferences` did not report (format-only blocks, split
and merged paragraphs).

**Fix.** A note pairs with the other document's note only through a reference the body diff
keeps. `KeptNoteReferences` now reports every reference the renderer writes once: in equal and
format-only blocks, and in the unchanged token runs of modified, split and merged paragraphs
(through tables' cells and block wrappers, as before). It no longer reports the references of a
paragraph the renderer replaces whole (`RequiresWholeParagraphReplace`, a paragraph holding a
field with no visible text), which are written twice. The content passes and their helpers are
removed. `Consolidate` had a second route to the same file: a base note a reviewer deleted is mapped to
itself under its base id, and that entry overwrote the entry of the reviewer's own note with the
same id (a new note, or a kept note the reviewer's document numbers differently), so that note's
citation was written with the deleted note's id. `IrCompositeMarkupRenderer` now writes the
identity entries first.

**Not covered.** A note cited more than once in an input (which Word itself refuses) is still
written with every citation naming one definition. Word does not allow a note reference inside a
text box, so references in text boxes of a modified paragraph are not tracked as kept.

**Code and tests.** `Docxodus/Ir/Diff/IrEditScriptBuilder.cs` (`KeptNoteReferences`,
`AlignNoteReferences`), `Docxodus/Ir/Diff/IrCompositeMarkupRenderer.cs`
(`RenderCompositeNoteScopes`); `DocxDiffNoteReferenceTests`, `IrSdtDiffWalkerTests`.

## An inline text box moves whole with its line (#1735)

A legacy text box in the line flow (no absolute position) is an inline object: Word breaks the
paragraph that holds it across pages like any other, and the box stays whole on its own line.

```xml
<w:p>
  <w:r><w:t xml:space="preserve">Item 1 … Item 3 of the field log … </w:t></w:r>
  <w:r><w:pict><v:shape type="#_x0000_t202" style="width:150pt;height:60pt" stroked="t">
    <v:textbox><w:txbxContent><w:p><w:r><w:t>Readings in litres per minute.</w:t></w:r></w:p>
    </w:txbxContent></v:textbox></v:shape></w:pict></w:r>
  <w:r><w:t xml:space="preserve"> Item 4 … Item 120 of the field log …</w:t></w:r>
</w:p>
```

Measured in desktop Word 2024 (Windows 11) by saving PDF through `SaveAs2`, on an A4 page with
1 in margins. The same document with a styles part setting Times New Roman 12 pt, so that both
renderers use metric-compatible faces:

| Output | Pages | Page 2 starts | Page 3 starts | Box |
| --- | --- | --- | --- | --- |
| Word 2024 | 3 | "pump before the evening shift. Item 40" | "pump before the evening shift. Item 83" | Whole on page 1 |
| Docxodus after the fix | 3 | same | same | Whole on page 1 |
| Docxodus before | `pagination_failure`: page 2 body content clipped | — | — | — |
| Same paragraph without the box (Word and Docxodus) | 3 | "Item 43" | "Item 86" | — |

Without a styles part Word sets the text in Aptos 12 pt and Docxodus in Times New Roman 10 pt (see
"A styles part without `w:pPrDefault`" above), so page counts differ (Word 4, Docxodus 3) while the
split and the box placement agree.

**Analysis.** The converter renders the box as `<span data-docx-textbox="true">` with
`display: inline-block`, its story paragraphs as block spans inside it. The paginator splits a
paragraph by cloning DOM ranges, and admitted only marked converter boxes (unrendered shapes, tab
segments, math, ruby) as units that move whole, so any other inline block made the paragraph
indivisible. An inline block lays out its content in its own formatting context, so no line, and
therefore no page boundary, can fall inside it.

**Fix.** `PaginationEngine.rangeAtomicInlineBoxes` admits every inline-block span, under the same
checks the marked boxes had: no picture or line break inside, and no positioned, floating or
transformed content. A rotated or vertical-text box still keeps its paragraph whole.

**Not changed.** Word sits the box on the line's baseline, so it rises above the text it shares a
line with: without a styles part, the box's story text prints 46 pt above that line's text. The
converter writes `vertical-align: top`, so the box hangs from the line's top and its story text
shares the line's baseline. The line is about as tall either way, so the page breaks agree.

**Code and tests.** `npm/src/pagination.ts` (`rangeAtomicInlineBoxes`);
`pagination-inline-layout-atoms.spec.ts` (`textbox`, `rotated-textbox`) and
`export-inline-layout-atoms.spec.ts` (`textbox`, `no-textbox`).

## A range boundary between the cells or rows of a table (#1737)

A row and a table admit range markup among their cells and rows (`CT_Row` and `CT_Tbl` include
`EG_RunLevelElements`), so a bookmark or a tracked custom XML range can sit there:

```xml
<w:tr>
  <w:tc>…<w:t>Step 1</w:t>…</w:tc>
  <w:customXmlInsRangeStart w:id="1" w:author="Reviewer" w:date="2026-01-05T09:00:00Z"/>
  <w:customXmlInsRangeEnd w:id="1"/>
  <w:tc>…<w:t>Load tray 1 and record the batch weight.</w:t>…</w:tc>
  <w:tc>…<w:t>3 minutes</w:t>…</w:tc>
</w:tr>
```

Measured with a 40-row, three-column table taller than an A4 page, one such pair in every row and
no other revisions, beside the same table without the pairs. Word 2024 (16.0 build 20326) opened each
read-only, set to All Markup, and saved it as PDF (`SaveAs2`, format 17):

| | Word 2024, All Markup | Docxodus before #1737, markup | Docxodus after, markup | Docxodus, final |
| --- | --- | --- | --- | --- |
| a pair between cells 1 and 2 of every row | 4 pages (13, 11, 11, 5 rows), no mark at all; `Revisions.Count` is 0 | export fails: `pagination_failure`, page 2 body clipped | 4 pages (12, 12, 12, 4 rows), split between rows; the bracket marks open cell 2 on a line of their own | 3 pages (16, 16, 8 rows) |
| no pairs (control) | 4 pages, the same rows per page | 3 pages (16, 16, 8 rows) | the same | the same |

**Analysis.** Word strips custom XML markup and its range markers on open (see the #1189 entry
above), so it draws nothing for these ranges and lays the table out as if they were absent.
Docxodus draws each custom XML revision boundary as a bracket mark under markup (#538). The
converter wrote whatever a row's or a table's non-cell children rendered straight into the `<tr>`
or `<table>`. HTML allows only cells in a row and only rows in a table, so the browser's parser
moved the marks out in front of the table, and the paginator, which splits a table only when its
wrapper holds nothing but the table and empty bookmark targets (#1456), kept the 40 rows as one
block taller than the page. A bookmark between rows went the same way: its `<a id>` landed at the
top of the table instead of at its row.

The page count that still differs is not about the ranges. The fixture has no styles part, which
Word sets in 12 pt text and Docxodus in 10 pt (the missing `w:rPrDefault` note in the #1652 entry).

**Fix.** `WmlToHtmlConverter.KeepContentInCells`, applied to a row's children (`ProcessTableRow`)
and to a table's (`ProcessTable`), moves what renders among the cells or rows into the adjacent
cell, where the same boundary inside that cell already rendered: at the start of the cell that
follows it (between rows, the next row's first cell), or at the end of the last cell when none
follows. A boundary between two cells marks where the next cell begins, and one after a row's last
cell marks where the row ends. The filler cell for an omitted `w:gridBefore` is not a cell of the
row, and an exact-height row's cell takes the content inside its clip box. Nothing is dropped: a
row or table with no cell of its own keeps the content beside its cells or rows. The bracket marks
stay, now inside the cell: Word offers no placement to follow. Tests: `TableRangeBoundaryTests`, `npm/tests/export-bookmarked-table.spec.ts`.

## Content wholly off the paper: Word prints what the paper holds (#1733, #1734)

Two layouts put source content entirely outside the paper. A fixed-layout table wider than its page
(fixed `w:tblLayout`, DXA `w:tblW` and grid):

```xml
<!-- A4 (11906 twips) with 1418-twip margins; the grid is 14700 twips wide -->
<w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="2200"/><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/>
  <w:gridCol w:w="1500"/><w:gridCol w:w="3000"/><w:gridCol w:w="3200"/></w:tblGrid>
<!-- the last row fills all seven columns: the sixth cell crosses the paper edge, the seventh starts past it -->
```

and a linked text-box story whose frames are offset below the paper:

```xml
<wp:positionV relativeFrom="paragraph"><wp:posOffset>10058400</wp:posOffset></wp:positionV> <!-- 11 in on 11.69 in paper -->
<wps:txbx id="1"><w:txbxContent><w:p>…</w:p><w:p>…</w:p></w:txbxContent></wps:txbx>   <!-- frame 1 -->
<wps:linkedTxbx id="1" seq="1"/>                                                     <!-- frame 2, same offset -->
```

Measured in desktop Word 2024 (16.0 build 20326, Windows 11) by `SaveAs2` to PDF and reading the PDF
text. LibreOffice was not measured.

| Document | Word 2024 | Docxodus before | Docxodus after |
|---|---|---|---|
| The table above | One page; the sixth cell's "Checked by" printed at the paper edge, the seventh cell's text absent | `source anchor tc:… has no measurable fragment` | One page, same text; `source_text_clipped` for the seventh cell's paragraph |
| Same table, last row five columns wide (control) | One page, all text | Exports | Unchanged |
| A 780pt fixed grid on Letter paper (`wideBodyTableDocx`) | Two pages; columns A–D printed, E absent | `has no measurable fragment` | Two pages, A–D; 39 `source_text_clipped` |
| A 540pt fixed header and footer grid on 360pt paper | Two pages; the third cell of each absent | `has no measurable fragment` | Same; one warning each for header and footer |
| The linked story above | One page, no box text | `source anchor p:… has no measurable fragment` | One page, no box text; `source_text_clipped` for both paragraphs |
| Same story offset 2 in (control) | Both paragraphs printed in frame 1 | Exports | Unchanged |
| A single unlinked box at the 11 in offset | One page, no box text | Exports with `source_text_clipped` | Unchanged |

Word applies one rule: the paper edge clips. Whatever of a table or a text-box frame lies past it is
not printed, a cell crossing it is cut there, and nothing about the off-paper part makes Word refuse
or move the content. Docxodus already clipped the same way and reported the partly cut table text
(`source_table_content_clipped`, #1563), but its PageMap completeness check admitted a source anchor
with no visible fragment only through named proofs, and none covered a table cell or a linked story.
An unlinked box is covered by its own proof, which binds each paragraph's original geometry to its
placement; a linked story cannot use it, because `flowLinkedTextBoxes` distributes the paragraphs
over the frames after the frames are placed.

**Fix.** `hiddenByPaper` (`npm/src/pagination.ts`) admits an element the paper alone hides: its
layout box has area and lies wholly outside the paper, it is visible under every other clip (so a
body band cutting content off still fails), and it is inside an authored box whose geometry comes
from the source, a fixed-width table or a linked frame placed from its source offsets on a
supported basis. Each such paragraph is reported as `source_text_clipped`, which strict content
policy rejects. A table, a frame or other content the layout placed off the paper still fails
completeness, as does an element with no box.

**Tests.** `pagination-table-clipping.spec.ts`, `page-map-source-textbox-clip.spec.ts`,
`export-wide-body-table.spec.ts`, `export-story-table-width.spec.ts`, `export-linked-textboxes.spec.ts`.

## Grid columns no row reaches (#1750)

A fixed-layout table whose rows all leave the last grid columns unused. The issue's case is #1733's
reproducer with `--fit`, on A4 with 1418-twip margins:

```xml
<w:tblPr><w:tblW w:w="14700" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
<w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="2200"/><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/>
  <w:gridCol w:w="1500"/><w:gridCol w:w="3000"/><w:gridCol w:w="3200"/></w:tblGrid>
<w:tr><w:trPr><w:gridAfter w:val="2"/></w:trPr>   <!-- every row: five of the seven columns -->
  <w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr>…</w:tc>
  <w:tc><w:tcPr><w:tcW w:w="2200" w:type="dxa"/></w:tcPr>…</w:tc>
  <w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/><w:gridSpan w:val="3"/></w:tcPr>…</w:tc></w:tr>
```

The other probes use a 1000/2500/1500/2000/2000-twip grid (9000 twips), `w:tblW` 9000 dxa and rows
of 1000/2500/1500-twip cells with `w:gridAfter w:val="2"`, varied one property at a time. Desktop Word
2024 (16.0 build 20326) opened each by COM; the table gives Word's cell widths (`Cell.Width`, in
points) and the grid it holds after opening (`Document.WordOpenXML`), and its PDFs
(`ExportAsFixedFormat`) confirm the positions: in the issue's table the second and third cells' text
starts at 227.1pt and 417.3pt from the paper's left edge (the issue measured 226 and 417), and in the
9000-twip table at 161.4pt and 386.5pt, the cumulative widths. Docxodus is the converter's HTML laid
out in Chromium. LibreOffice was not measured.

| Probe | Word 2024 cell widths | Grid Word holds | Docxodus 16.0.0 | Fixed |
| --- | --- | --- | --- | --- |
| the issue | 155.65, 190.25, 389.1 | 3113, 3805, 7782 | 90, 110, 225 | 155.5, 190.0, 388.8 |
| 9000-twip grid | 90, 225, 135 | 1800, 4500, 2700 | 50, 125, 75 | 89.8, 224.6, 134.8 |
| the same in mode 15; with `w:wAfter` 4000 or 1000; with no `w:gridAfter` (the cells stop) | 90, 225, 135 | 1800, 4500, 2700 | 50, 125, 75 | 89.8, 224.6, 134.8 |
| `w:tblLayout` autofit, or absent | 90, 225, 135 | 1800, 4500, 2700 | 50.4, 124.9, 75.3 (autofit) | 90.4, 224.0, 134.9 (autofit) |
| `w:tblW` 5000 pct | 90.9, 227.25, 136.35: 100% of the text width | 1818, 4545, 2727 | unused columns kept | widened in proportion |
| `w:tblW` auto or absent | 50, 125, 75; the table 250pt wide | 1000, 2500, 1500 | 50, 125, 75 in a 450pt table | 50, 125, 75 in a 250pt table |
| `w:tblW` 5000 dxa | 50, 125, 75 | 1000, 2500, 1500 | in a 450pt table | in a 250pt table |
| rows reach 3, 4 and 3 columns | 64.3, 160.7, 96.45 (+128.55 in the second row) | 1286, 3214, 1929, 2571 | 50, 125, 75 (+100) | 64.2, 160.4, 96.3 (+128.4) |
| one row fills the grid (control) | 50, 125, 75 (+100, 100) | unchanged | same | same |

Word's rule, from the grids it holds: grid columns that no row's cells reach are not part of the
table. Word removes them, with the `w:gridAfter` and `w:wAfter` that covered them, and lays the remaining
columns out across the table's width in proportion to their widths. A `w:wAfter` does not keep the
columns, and a column any one row reaches stays, at the same proportional width. With no table
width (`auto` or absent) nothing widens, and the table ends where its rows do.

Docxodus wrote every `w:gridCol` to the HTML `colgroup`. CSS gave the unreached columns their width,
so the rows ended short of the table and every cell boundary sat at its grid offset. `CreateColGroup`
(`WmlToHtmlConverter.cs`) already left out a `w:gridBefore` prefix every row omits; it now keeps
only the columns from there to the furthest any row's cells reach (`TableRenderingGrid.ReachedColumns`).
CSS then spreads a fixed table's width over the columns that remain in proportion, as Word does.

**Not modelled**, found with the same probes:

- Word sizes the columns by the cells' `w:tcW` where they disagree with `w:tblGrid`. Full rows of
  2000, 2000, 1000, 2000 and 2000-twip cells on the 1000/2500/… grid lay out at 100, 100, 50, 100
  and 100pt in Word; Docxodus keeps the grid's 50, 125, 75, 100 and 100.
- A fixed table whose `w:tblW` (6000) is narrower than its grid (9000) shrinks in proportion in Word
  (33.65, 83.05, 50.1, 66.6, 66.6); CSS keeps the grid's widths.
- A prefix every row omits (`w:gridBefore w:val="2"` on every row of the 9000-twip grid, cells of
  1500, 2000 and 2000 twips) is also widened to the table width (122.7, 163.65, 163.65), but Word keeps
  the prefix's own 175pt before the cells: their text starts at 246.4pt. Docxodus already left that
  prefix out of the `colgroup` and lays out the same widths, starting at the table's edge.

**Tests.** `TableHorizontalPlacementTests` (`Columns_no_own_row_reaches_leave_the_grid`,
`A_trailing_column_another_own_row_reaches_stays_in_the_grid`) and
`npm/tests/export-table-unused-columns.spec.ts`.

## Strict and Transitional write some values differently (#1758)

A Strict package is not a Transitional package with other namespace URIs. Two kinds of value are
spelled differently in the two conformance classes, and `StrictOoxmlNormalizer` used to rewrite only
the URIs:

```xml
<!-- Strict, as the Strict save writes it -->
<w:cnfStyle w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:oddVBand="0"
            w:evenVBand="0" w:oddHBand="0" w:evenHBand="0" w:firstRowFirstColumn="0"
            w:firstRowLastColumn="0" w:lastRowFirstColumn="0" w:lastRowLastColumn="0"/>
<a:schemeClr val="accent1"><a:lumMod val="50%"/></a:schemeClr>
<wp14:pctWidth>40%</wp14:pctWidth>

<!-- Transitional, as the Transitional save writes the same content -->
<w:cnfStyle w:val="100000000000" w:firstRow="1" … w:lastRowLastColumn="0"/>
<a:schemeClr val="accent1"><a:lumMod val="50000"/></a:schemeClr>
<wp14:pctWidth>40000</wp14:pctWidth>
```

Word 2024 (16.0.20326, Windows) saved the same documents both ways (`SaveAs2` with formats 24 and 12):
a styled table, two charts, a gradient-filled shape with shadow, glow and reflection, a shape sized
and placed relative to the margin, text with glow, shadow and reflection, and a picture with
brightness, contrast, saturation and sharpen corrections. LibreOffice was not available for this check.

| Value | Strict | Transitional | Docxodus before the fix |
| --- | --- | --- | --- |
| DrawingML percentages in `a:` (colour transforms, `a:gs/@pos`, `a:miter/@lim`, `a:defRPr/@baseline`, `a:scrgbClr`, `a:reflection`, `a:lum` brightness and contrast) | `50%`, `-38%`, `12.5%` | `50000`, `-38000`, `12500` | Strict form copied through |
| The same types in Office 2010 extensions: `a14:sharpenSoften/@amount`, `wp14:pctWidth` and its siblings, `cs:defRPr/@baseline` | `100%`, `40%` | `100000`, `40000` | copied through |
| `w14` text effects (`w14:alpha`, `w14:gs/@w14:pos`, `w14:reflection`) | `35000` | `35000` | unchanged, correctly |
| Chart values (`c:gapWidth`, `c:overlap`, `c:holeSize`) | `219`, `-27`, `75` | the same | unchanged, correctly |
| `w:cnfStyle` | the twelve flags | `w:val` and the twelve flags | no `w:val` |
| `w:zoom/@w:percent` | `100%` | `100` | copied through; valid in both |
| Twips measures (`w:pgSz`, `w:pgMar`, `w:tcW`, `w:tblInd`, `w:defaultTabStop`, …) | `612pt`, `5.40pt` | `12240`, `108` | copied through; **not fixed**, see below |

The Open XML SDK validator (`FileFormatVersions.Microsoft365`) types the DrawingML percentages as
integers and requires `w:cnfStyle/@w:val`, so a redline of two valid Strict documents failed
validation: the issue's pair gave six errors, and a Strict document with a theme, two charts and a
table gave 276, nearly all percentages. Word opens such a redline and reads `50%` where it expects
`50000`, but Docxodus's own shape renderer did not: `WmlToHtmlConverter.Shapes` parses `a:lumMod`
as a number and dropped `50%`, so a darkened Strict shape was drawn at full brightness.

**`w:val` order.** The twelve `w:val` digits do not follow the order the corner attributes are
declared in. A table style that shades each corner cell differently, saved as Transitional, writes
the top-left cell as `001000000100` and the top-right as `000100001000`: digits 9 to 12 are the
top-right, top-left, bottom-right and bottom-left cells (`firstRowLastColumn`, `firstRowFirstColumn`,
`lastRowLastColumn`, `lastRowFirstColumn`), the cell-mask order of ST_Cnf. `FormattingAssembler`
already read `w:val` in that order.

**Fix.** `StrictOoxmlNormalizer.RewriteTree` parses each Strict part once, after the URI
substitution, and runs both tree rewrites on it: the existing shape-namespace unfold and
`ConvertStrictValues`. `PercentageAttributes` lists, by element, every attribute whose type is one of
DrawingML's percentage types (ST_Percentage, ST_PositivePercentage, ST_FixedPercentage,
ST_PositiveFixedPercentage, and the text spacing, font scale and bullet size types built on them).
It is drawn from the ISO/IEC 29500-4 DrawingML schema and from the Open XML SDK's ranges for the a14
picture effects. Each value ending in `%` becomes thousandths, rounded half away from zero. A value
with no `%` is already Transitional and is left alone, and so is free text that reads like a
percentage (`descr`, `tooltip`, `c:numFmt/@formatCode="0%"`), because only the listed attributes are
read. The `wp14` relative size and position elements get the same conversion to their text. A
`w:cnfStyle` without `w:val` gains one, spelled from its flags in `W.CnfStyleValFlags` order, which
`FormattingAssembler` now uses too.

**Not fixed: universal measures.** The Strict save writes every twips measure as a universal measure
(`w:pgSz w:w="612pt"`, `w:tcW w:w="156pt"`, `w:tblInd w:w="5.40pt"`), and the validator rejects these
in Transitional: 33 errors remain on the Strict document above once the percentages are converted.
Readers that go through `AttributeToTwips` (`PtOpenXmlUtil`) accept the units, but several parse
an integer and fall back to Letter or fail (page size in HTML, `GetSectionInfo`, `SetPageSetup`,
the column operations under a spanning cell). These read units now; see #1764 below. The SmartArt diagram attributes (`dgm:prSet/@custScaleX` and its siblings, `ST_PrSetCustVal`)
are typed as integers by the SDK, but the Strict save of a resized SmartArt node could not be captured
by COM, so they are not converted. A Strict part inside a Transitional package (the chart of #1702)
was not converted either, because the normalizer ran only on packages whose main part is Strict; it
is now (#1764 below).

Tests: `StrictOoxmlNormalizerValueTests`.

## Universal measures, and a Strict part inside a transitional package (#1764)

ECMA-376's twips types (`ST_TwipsMeasure`, `ST_SignedTwipsMeasure`, and the measure form of
`ST_MeasurementOrPercent`) admit a universal measure (a number and one of `cm`, `mm`, `in`, `pt`,
`pc`, `pi`) in Transitional as well as Strict, and a Strict save writes every twips measure that way.
A desktop word processor (build 16.0.20326, Windows) saved one document as Strict:

```xml
<w:pgSz w:w="595.30pt" w:h="841.90pt"/>
<w:pgMar w:top="56.70pt" w:right="56.70pt" w:bottom="56.70pt" w:left="56.70pt" w:header="35.40pt" w:footer="35.40pt" w:gutter="0pt"/>
<w:tblW w:w="481.90pt" w:type="dxa"/>  <w:tcW w:w="240.95pt" w:type="dxa"/>
<!-- styles.xml: a paragraph style, a table style, and the document defaults -->
<w:spacing w:before="18pt"/><w:ind w:start="36pt"/>
<w:tblInd w:w="5.40pt" w:type="dxa"/>
<w:spacing w:after="8pt" w:line="13.90pt" w:lineRule="auto"/>
<!-- numbering.xml and settings.xml -->
<w:ind w:start="36pt" w:hanging="18pt"/>  <w:defaultTabStop w:val="36pt"/>
```

`w:gridCol` stays in twips (`4819`) and `w:sz` in half-points (`24`). An auto line spacing is written
as points too: `13.90pt` is 278 twips, the same number Transitional writes as 240ths of a line
(`w:line="278"`), so reading it as a twips measure gives the right value.

| Reader | Strict copy (units), before the fix | Transitional copy (twips) | Desktop word processor, either copy |
| --- | --- | --- | --- |
| `GetSectionInfo` | 12240 × 15840, margins 1440 (Letter fallback) | 11906 × 16838, margins 1134 | A4, 56.7pt margins |
| `SetPageSetup(MarginTopTwips = 720)` | other margins rewritten to 1440, header/footer to 720 | others kept | top 36pt, others 56.7pt |
| `SetPageSetup(Landscape = true)` | rotated Letter: 15840 × 12240 | 16838 × 11906 | 841.9 × 595.3pt |
| `InsertTableColumn`/`DeleteTableColumn` under a spanning cell | "The input string '240pt' was not in a correct format." | succeed | (fixed outputs open, laid out alike) |
| `GetFormatting`, `ListStyles`, `GetListMembership` indents and spacing | null | 720, 360 | 36pt, 18pt |
| Paginated HTML page; table and cell widths | 612 × 792pt; no widths | 595.3 × 841.9pt; 240pt, 120pt | A4; cells 240pt and 120pt |

LibreOffice was not available for this check. The readers that already went through
`WordprocessingMLUtil.AttributeToTwips` (margins, indents, spacing, tab stops in the HTML render)
read the Strict copy correctly; the ones above parsed an integer. They now read through
`WordprocessingMLUtil.TryAttributeToTwips` and `TryStringToDecimalTwips`, the same unit conversion
for readers that fall back on a value they cannot read rather than throw. The conversion to
Transitional still copies the units through: they are valid ECMA-376 Transitional, and reading them
also covers a Transitional document that writes them, though the Open XML SDK validator flags them
(see #1758 above).

**A Strict part in a transitional package.** `StrictOoxmlNormalizer` converted a package only when
its main document part was Strict, so a chart part written in the Strict namespaces inside a
Transitional package (the shape of #1702) kept its Strict names, and the chart renderer, looking for
`c:chart` under the Transitional name, drew an empty frame. The word processor opens either copy with the chart's
values (41, 36, 29). The normalizer now decides per part: in a Transitional package, each XML part
whose own root element is in a Strict namespace is converted, URIs and values alike (`a:lumMod
val="75%"` becomes `75000`), and every other part is left byte for byte, so Transitional text that
merely mentions a Strict URI is untouched. A Strict package still converts as a whole.

Tests: `UniversalMeasureReadingTests`, `TwipMeasureParsingTests`,
`StrictOoxmlNormalizerValueTests.A_strict_part_in_a_transitional_package_is_converted_alone`.

## A title page turned off on a section break inside the body (#1771)

Original: two sections, each with `w:titlePg` and a first-page and a default header. Revision: the same
body with neither.

```xml
<!-- original: the first section's break; the final section's w:sectPr is the same -->
<w:p><w:pPr><w:sectPr>
  <w:headerReference w:type="first" r:id="f"/><w:headerReference w:type="default" r:id="d"/>
  <w:pgSz w:w="12240" w:h="15840"/><w:titlePg/>
</w:sectPr></w:pPr>…</w:p>
<!-- revision -->
<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>…</w:p>
```

Title page per section (Docxodus columns resolved with `RevisionProcessor`):

| | Redline | After reject | After accept |
| --- | --- | --- | --- |
| Desktop word processor (build 16.0.20326), its own compare | on, on; no section revision | on, on | on, on |
| Docxodus `54eb5836` | off, off; `w:sectPrChange` on the final section only | **off**, on | off, off |
| Docxodus with the fix | off, off; `w:sectPrChange` on both | on, on | off, off |

LibreOffice was not available for this check.

The reference compare does not compare `w:titlePg`: it keeps the original's value in every section and
records no revision, so its accept does not give the revision. Docxodus archives the change, so both
round trips hold, but before the fix only the final section did. An inline break's paragraph counted
as changed under `ModeledOnly` only for page size, margins, orientation or section type
(`IrModeledFormat.SectionKey`), and an unchanged paragraph is emitted as the revision's copy, section
properties included. `IrMarkupRenderer.ReconcileSectionBreaks` now archives any property that differs on
a section break both documents share, as the final section always has; the revisions list still reports
modeled section properties only. The reference application reads that inline archive correctly. It
mishandles a final-section archive that leaves a default out; see #1775.

The same copy also carried the revision's `w:headerReference`/`w:footerReference` ids, which name parts
of the revision's package; it now keeps the original's references, which the header/footer planner
binds against.

Tests: `BlockFormatChangeTests.MidDoc_inline_sectPr_change_outside_the_modeled_fields_is_tracked_under_either_policy`,
`DocxDiffHeaderFooterReferenceTests.TitlePageTurnedOff_RejectRestoresEverySection`,
`DocxDiffHeaderFooterReferenceTests.RevisionPartsUnderTheirOwnIds_RejectRestoresEachSection`.

## A section property change that leaves a default out (#1775)

Original: one section, portrait Letter. Revision: the same section in landscape.

```xml
<!-- original -->  <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
<!-- revision -->  <w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>
<!-- redline before the fix -->
<w:sectPr>
  <w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>
  <w:sectPrChange …><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:sectPrChange>
</w:sectPr>
```

The specification makes an omitted `w:orient` portrait, so the archive above is complete as written, and
Docxodus's `RevisionProcessor` rejects it to portrait. The issue reports (desktop word processor build
16.0.20326, not re-run for this fix: no such application is available where it was made) that:

| | Orientation after reject | Title page in the redline (final section, `w:titlePg` turned off) |
| --- | --- | --- |
| Desktop word processor, the redline above | landscape | on, and no revision listed |
| Desktop word processor, `w:orient="portrait"` / `<w:titlePg w:val="0"/>` written out | portrait | off, one revision |
| Desktop word processor, its own compare | portrait (archive writes `w:orient="portrait"` and the full `w:pgMar`) | tracks no `w:titlePg` change |
| Docxodus `RevisionProcessor`, either shape | portrait (`w:orient` written out after the fix) | off |

That application appears to read a value one side of a section change leaves out as unchanged, not as
its default. `IrMarkupRenderer.ApplySectPrChange`, which every section change goes through (final and
inline sections, the comparison of several reviewers and the header/footer title-page binding), now makes
each side state the values the other states that have a specified default: the default for an omitted
attribute (`w:pgSz/@w:orient`, `w:cols/@w:num` and `@w:sep`, `w:pgNumType/@w:fmt`, `w:docGrid/@w:type`) or
element (`w:type`, `w:vAlign`, `w:textDirection`), and `w:val="0"` for a toggle (`w:titlePg`, `w:bidi`,
`w:rtlGutter`, `w:noEndnote`) the other side has on. Page size and margins without an element, a page-numbering
start, line numbering and page borders have no specified default and are written as before, as is
`w:formProt`, whose omitted reading under forms protection was not settled. No column count is written beside
explicit `w:col` children. The defaults live in `Internal/SectionPropertyDefaults`.

Writing a default out changes the XML a resolved redline holds (reject now gives `w:orient="portrait"`), and
Docxodus's own readers treated a stated default as different from an omitted one: the IR mapped a missing
`w:orient` to "unset" but `"portrait"` to "not landscape", and the section digests hashed the raw XML. Every
section comparison now drops values that only restate a default first, so a resolved redline compares equal
to the document it restores, and two documents that differ only in spelling a default out are not a change.

The same issue reported that a paragraph whose only change was its section break gave every run an
empty `w:rPrChange`; `EmitFormatOnlyParagraph` now leaves a run unmarked when every original run under its
text has its formatting. (The cursor that loop uses counts only `w:t`, so after a `w:sym` it reads the wrong
original run; that older defect is #1784.)

Tests: `BlockFormatChangeTests.A_section_change_archives_the_default_orientation_it_restores`,
`BlockFormatChangeTests.A_toggle_one_side_leaves_out_is_written_as_off`,
`BlockFormatChangeTests.A_resolved_redline_compares_equal_to_the_document_it_restores`,
`BlockFormatChangeTests.A_stated_default_and_an_omitted_one_are_not_a_section_change`,
`BlockFormatChangeTests.A_value_written_out_beside_an_extension_property_keeps_schema_order`,
`BlockFormatChangeTests.A_paragraph_whose_only_change_is_its_section_break_has_no_run_format_change`.

## A header or footer reference without `w:type` (#1803)

The schema requires `w:type` on `w:headerReference` and `w:footerReference`; some generators leave it
out. Original: one section whose header is referenced without a type. Revision: the same, with a word
added to the header.

```xml
<w:sectPr><w:headerReference r:id="rStory"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
```

| | Reads the untyped reference as |
| --- | --- |
| Open XML SDK 3.5.1 validator | invalid: `Sch_MissRequiredAttribute`, "The required attribute 'type' is missing" |
| LibreOffice 25.8.7.3 | no reference: the PDF it exports has no header, while the same document with `w:type="default"` shows it |
| Docxodus `WmlToHtmlConverter` (`--render-headers-footers`) | no reference: the header is not rendered |
| Docxodus IR reader (`IrReader.ReferenceKind`) and session metadata (`BlockMetadataOps.ParseRefKind`) | the default story |
| Word | not checked |

The comparison reads stories through the IR reader, so it compares the default header of both documents
and redlines it. Before the fix, binding that story to its section (`BindHeaderFooterReference`) and
re-attaching an orphaned story (`EnsureStoryReference`) looked for a literal `w:type="default"`, found
none beside the untyped reference, and added one: the section then had two default references, to the
same part, or after a new section break to two different parts. Both now compare
`IrReader.ReferenceKind`. Binding prefers a typed reference of the story's kind; when the section has
none, it rebinds the untyped one and writes `w:type` on it, so LibreOffice and the HTML converter show
the redlined story too. Besides the typed duplicates it already removed, only another reference of the
kind to the same part is removed as a duplicate. A
reference the comparison does not bind keeps its bytes, missing attribute included.

Tests: `UntypedStoryReferenceTests`.

## A cross-reference's cached result in simple and complex form (#1844)

Original and revision differ only in the cached result of one `REF` field in the middle of a sentence. The
field is written either as a simple field or in run-based form; a literal-text pair is the control.

```xml
<!-- simple form; the revision caches 21.8 -->
<w:p><w:r><w:t xml:space="preserve">Record the survey at point </w:t></w:r>
  <w:fldSimple w:instr=" REF RidgeMarker "><w:r><w:t>16.4</w:t></w:r></w:fldSimple>
  <w:r><w:t xml:space="preserve"> before leaving the ridge.</w:t></w:r></w:p>
<!-- run-based form of the same field -->
<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF RidgeMarker </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>16.4</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>
```

Each pair was also run with `w:fldLock="1"` on the field, which no comparison treated differently.

| Input form | Docxodus `2ab56798` | Docxodus with the fix | Desktop word processor (build 16.0.20326), its own compare | LibreOffice Writer 25.8.7.3 Compare Documents |
| --- | --- | --- | --- | --- |
| Simple field | The whole paragraph deleted and inserted | `16.4` deleted, `21.8` inserted | `16.4` deleted, `21.8` inserted | No revision |
| Run-based field | `16.4` deleted, `21.8` inserted | Unchanged | `16.4` deleted, `21.8` inserted | No revision |
| Literal text | `16.4` deleted, `21.8` inserted | Unchanged | `16.4` deleted, `21.8` inserted | `16.4` deleted, `21.8` inserted |

In the reference application's redline the simple field is written in run-based form, with the begin,
instruction and separator outside every revision, then `<w:del>16.4</w:del><w:ins>21.8</w:ins>`, then the
end. Accepting gives one live field with the instruction, result `21.8` and its lock state; rejecting gives
`16.4`. LibreOffice records no revision for a changed field result and keeps the revised value.

Docxodus hashed the whole `w:fldSimple` element into the paragraph's field-carrier digest, so any change to
its cached result sent the paragraph down the whole-paragraph replacement path. The digest now covers only
the field's own state: its attributes (instruction, `w:dirty`, `w:fldLock`) and `w:fldData`
(`IrReader.BuildFldSimple`). A change to the code or state still replaces the paragraph. A cached-result edit
is ordinary content, as it already was for a run-based field. When an edit reaches inside a simple field's
result, the redline's source slicer walks that paragraph's simple fields as their run-based equivalent on
both sides (`SourceRunModel.ExpandSimpleFields`, built on the existing `ExpandFieldForRevision`), so the
field's characters and instruction are kept once and only the result is tracked. A simple field no edit
reaches keeps its source form. The plain paired paragraph, a moved-and-edited paragraph and a consolidated
paragraph all take this path; splits, merges and cross-paragraph rewrites still replace any paragraph
holding a field.

Tests: `IrFieldEnvelopeMarkupRendererTests.CachedReferenceResult_TracksOnlyTheResultAndResolvesToOneLiveField`,
`IrFieldEnvelopeMarkupRendererTests.Consolidate_SimpleFieldResultAndNearbyEdit_TrackOnlyTheChangedWords`.

## A field nested in another field's code (#1875)

Word shows a field's result only. Whatever sits between a field's begin and separate characters is its
code, and a field nested there is part of that code: the outer field reads the nested field's result in its
place, and does not show it. Templates nest fields this way often: an IF on
PAGE in a header, a HYPERLINK or INCLUDEPICTURE address built from a MERGEFIELD.

```xml
<w:p>
  <w:r><w:t xml:space="preserve">If: </w:t></w:r>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>1</w:t></w:r>                                  <!-- the nested PAGE's cached result -->
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
  <w:r><w:instrText xml:space="preserve"> &gt; 1 "Later" "First" </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>First</w:t></w:r>                              <!-- the IF's cached result -->
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
</w:p>
<!-- { HYPERLINK "{ MERGEFIELD Url }" }: the MERGEFIELD caches https://example.test/merged, the link shows Visit -->
<w:p>
  <w:r><w:t xml:space="preserve">Merge: </w:t></w:r>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText xml:space="preserve"> HYPERLINK "</w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText xml:space="preserve"> MERGEFIELD Url </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>https://example.test/merged</w:t></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
  <w:r><w:instrText xml:space="preserve">" </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>Visit</w:t></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
</w:p>
```

Measured on authored fixtures:

| Case | Word reference PDF | LibreOffice 25.8 | Docxodus before | Docxodus after |
|---|---|---|---|---|
| `{ IF { PAGE } > 1 "Later" "First" }` | `If: First` | `If: Later` (evaluates the IF itself) | `If: 1First` (with `StampReferenceFields`, paginated or page-stamped HTML also marked the `1` as a page number) | `If: First` |
| `{ HYPERLINK "{ MERGEFIELD Url }" }` | `Merge: Visit`, linking to `https://example.test/merged` | `Merge: https://example.test/mergedVisit`, no link | merged address shown before `Visit`; `href="{ MERGEFIELD Url }"` | `Visit`, linking to the merged address |
| `{ HYPERLINK "{ QUOTE "https://example.test/quoted" }" }`, result `Go` | `Go`, linking to `https://example.test/quoted` | `Quote: https://example.test/quotedGo`, no link | address shown before `Go`; `href="{ QUOTE "` | `Go`, linking to the quoted address |
| `{ HYPERLINK "https://example.test/plain" }` (control) | link to that address | link to that address | same | unchanged |

So the link's target is the code with each nested field replaced by its cached result (these fixtures do
not show whether Word recalculates a nested field first; its cached result is what Docxodus reads). LibreOffice is no
oracle here: it shows a nested field's result as text and makes no link of such a HYPERLINK field, and it
recalculates the IF.

Docxodus already hid what a nested field would show, but only in a part that also held a field the
converter evaluates (a form field, TITLE, DOCPROPERTY or STYLEREF): the field-evaluation pass
(`NormalizeFieldResults`, `ReadRenderableFields`) marks every run child and `w:fldSimple` inside another
field's code hidden, and the run, tab-measurement, footnote-numbering and empty-paragraph paths all skip
marked elements. That pass now also runs on every rendered story in which a field's code holds a nested
field's result or a simple field (`HasFieldInInstruction`); a nested field with no result, such as the data
field a citation manager nests in each citation's code, shows nothing and does not start it. Field grouping
(`ConvertContentThatCanContainFields`) converts an instruction element by element in every mode, a stamped
reference field's included, so a PAGE or REF field there gets no page-number or reference marker, which the
paginator would fill in; with `StampReferenceFields` it used to group the instruction's fields.

The session still counts the hidden text as the paragraph's text (a nested result is ordinary run text to
it), and the browser editor diffs a block's text against the session's and sends its offsets there. So in
HTML an editor addresses (anchors stamped), a field whose code holds hidden text renders as one atom, as a
stamped reference does: `<span data-field="atom" data-field-type="IF" data-field-cached="1First">First</span>`,
holding its result, its cached text the session's text for the whole field in that paragraph (`FieldAtom`).
Its kind, `atom`, is one the paginator never fills in, even for a PAGE field (a page-number marker in page view
carries the text itself). A link holds its atom (`<a href="…"><span data-field="atom" …>Visit</span></a>`): a
link in an editable block stays inert to a click, while one inside the atom's non-editable island would be
followed. Links can still end up inside an atom: a link in an atom's result (an IF whose result holds a
HYPERLINK field or a `w:hyperlink`), and the pieces of a link split around a note reference or a comment marker
in its text (#1878), which sit inside the atom the marker is in
(`<span data-field="atom" …><a href="…">Title</a><a href="#fn-1" class="footnote-ref" …>1</a><a href="…"> More</a></span>`).
They keep their targets in the HTML, which an export of anchor-stamped HTML needs, and stay safe in the editor:
the editor stops a click or a middle click on any `a[href]` inside a field marker with one handler on each block (`stopFieldLink`, in the capture phase, so a page handler that stops the event at the link does not defeat it), not one per link, so a field Chromium replaces with a copy of itself (#1887) stays guarded.
The editor counts the atom's text, keeps the caret out of it and deletes it whole, so typing goes before or
after the field and Backspace beside it removes the field's text, hidden and shown together, rather than only
the hidden part. Typing over a selected atom replaces a span that starts in the field's code and reaches past
it; the session puts the new text before the field (`OutsideFieldCode` in `DocxSession`), untracked or as a
tracked insertion, where it shows, and still deletes the span. Put in the span's first run, the nested result,
it would be code. For a field begun in an earlier paragraph the text goes at the start of the field's result in
this one, else after its end. The place is the field character itself, found again once the span is deleted (a
tracked deletion rewrites runs): its run is cut there when it holds other text on that side, and a span's ends are
read at the text holding them, since one run can hold a separate character and the result after it. A span wholly inside one field's code, which only an agent addresses (part of a
merged address), is edited in place. The session cannot tell typing over a field that shows nothing from an
agent replacing that field's nested result (the span is the same), so the editor sends typing over an atom as
two edits in one undo step: the text, inserted beside the field while it stands, then the deletion of the
field's text wherever the insertion left it (before #1886 the engine put text inserted at a field's start after
the field when the field's begin character shared a run with the text before it). The editor keeps each atom's
element with its place in the committed text (its length without the converter's direction marks). An atom is still
there when its element is, or when an element nothing accounts for has its kind, type and counted text and the text
before it or after it is as it was: Chromium swaps the element of the atom after a link holding only an atom (as a
link built from a merged address was until #1899) for a copy during some key presses that change nothing (ArrowRight,
then Delete), and an edit must not read that as a removed field (#1887). The editor commits a block's change part by part (#1886): each atom the edit left divides the committed text and
the block's text, and each part between atoms that changed is one span, from its first changed character to its
last (`editSpans`); the spans go to the session last first, in one undo step. As one span from the first changed
character to the last, edits on both sides of an atom, made before the block committed, covered it and rewrote the
field as text, its hidden code included, and deleting literal text alike the next atom's counted text could take
that atom's characters instead of the literal. An atom an edit took out goes whole: the text diff is bounded to cover
it, so no character of its counted text is matched with the same character beside it or typed in its place. Only
when the atoms left are not in their recorded order is the edit one span; one the diff then puts partly inside an
atom still there moves to the atom's edge, still covering every atom taken out and touching no other, else widens to
cover it. A selection holding an atom, and a link built around one, are not dragged: dropped, the atom would be the
text it shows, a copy that is no field. The editor also handles the keys and the pointer beside an atom itself
(#1886): Backspace just after, or Delete just before, an atom removes the atom's box (with a link holding nothing
else), as a tab's box is removed, where Chromium's own deletion took the atoms after it and the text beyond them,
even with the atom alone selected, and in a right-to-left paragraph took only the converter's direction mark; a click
inside an atom puts the caret beside it on the side clicked, and a double click selects it, where typing went
nowhere. Any edit of a selection holding an atom is made by script: the selection is taken, each atom's whole box with
it, then typed or pasted text goes in at the caret, and an IME composition starts there. Chromium composes nothing over
a non-editable box, and with a link built around an atom on each side of the selection
(`<a href><span contenteditable="false" data-field>…</span></a><span contenteditable="false" data-field>b</span><a
href><span contenteditable="false" data-field>…</span></a>`, the middle atom selected) its own typing, deletion, paste
or cut removed the selected atom, the second link and the rest of the paragraph, with no script running, and inserted
nothing. Only a selection within the atom's paragraph is taken so: one reaching other paragraphs is left to the browser,
as the editor commits only the paragraph it is in. Backspace and Delete take an atom only when nothing that shows lies
between it and the caret: an image beside an atom takes no offset. ArrowRight over a link built around an atom stops inside the link, past the
atom, and Shift+ArrowRight from there selects only the link's edge, over which Chromium's own typing inserted nothing:
such a selection is a caret at its end outside the link. A field
pasted in the editor is the clipboard's plain text, what the field shows; its HTML is never inserted. A copy
or cut across paragraphs writes each field as the text it shows too, and puts one line break between paragraphs, an
empty paragraph an empty line, a copy each list item's number; the browser's own copy put a blank line between them,
and the space an empty paragraph renders as was its text in a cut (#1886). The editor writes the clipboard of every
copy or cut that spans paragraphs or touches a paragraph holding a field, also one that starts in the editor outside
every paragraph (fired at the document), with each element's formatting in its style and without `data-committed-text`
or `data-field-cached`, which hold the text the page hides. A copy of a selection that starts outside the editor, in
the host page, is the browser's own, and its HTML still carries those attributes; keeping hidden text out of the
page's attributes altogether would close that too. A paragraph that shows nothing but fields (an
atom with an empty result, a page field with none) renders a placeholder space the session does not hold, after the
fields. The editor, reading the session's own text to know it is the placeholder (#1887), makes it the break Chromium
holds the caret with on a line that shows nothing, which no offset or commit counts (#1886). The block's text is then
the session's from the start: a command right after typing there (bold, a font size, a comment, Tab, find and replace,
a selection into the next paragraph) acts on the typed text, where it was refused or landed one character late, and
nothing is taken out of the paragraph by script later, which had put the browser's own undo history out of step with
the page. Backspace at the end of such a paragraph takes the field, as beside any field that shows nothing. The break
Chromium puts before such fields when a deletion leaves the paragraph showing nothing (Backspace taking the only
character shown beside them) goes to the paragraph's end right after the deletion, where it is that placeholder too;
before, it was saved as a line break, at once or once text was typed beside it. A field inside a rendered tracked
deletion is not part of the paragraph's text.
Without it, typing at the end of `If: First tail` landed inside `tail`, and an edit after a merged link
rewrote the hidden address. Fields a revision mark starts are atoms inside it, and the text before a tab
groups its fields when one hides code text. Hidden code text converted outside any field's grouping is still
counted, by an empty `<span data-field="code" data-field-cached="…">` (`HiddenFieldCode`). A HYPERLINK field not
inside a `w:hyperlink` is no atom (#1899): its code converts this way, so a link built from a merged address is a
link whose start holds such markers for the address, one for each merged part, and its display text is edited in
place. Other HTML leaves hidden content out with no marker.
Anchor-stamped HTML therefore carries a field's hidden code text, such as a merged address or a nested PAGE
result, in `data-field-cached`. A tab in a field's code is hidden with
the rest of it and takes no part in tab layout (`HasShownTab`); a symbol there is hidden too.

A HYPERLINK field's target comes from `FieldRetriever.EvaluatedInstrText`, the code with each nested field's
cached result (a simple field's content included) in place of its code; a field nested in that field's own
code adds nothing, and nor does a live field's nested result tracked as removed (`w:del`, `w:moveFrom`).
`HyperlinkInstruction.Target` reads each result literally, as one stretch of the operand it is part of, so
a merged `C:\Docs\file.pdf`, `\\server\share\doc.pdf` or `https://a.test/?q="x"` is the address as
written rather than code syntax (backslash escapes, quotes). An empty result is an empty operand, so a `\l`
location built from one names nothing. A deleted simple field's `w:delText` is its result as its `w:t` is. A stamped reference field reads its bookmark
from the evaluated code too (`{ REF Mark{ PAGE } }` names `Mark1`); kind detection and the page-number parser
still read `FieldRetriever.InstrText`. The IR reads a HYPERLINK field's code on its own (`IrReader`'s inline
walker), as written, so for an address built from a nested field the IR's target and the HTML link's differ.

Bookmarks, comment ranges and revision marks in a field's code are not run children, so the pass leaves them
in place (a bookmark there stays a link target); a comment or note reference run there is hidden, as it
already was in parts with evaluated fields.

Edits at a field's edges (#1886). Generated documents often put a field character in the run of the text beside
it: `<w:r><w:t>Page </w:t><w:fldChar w:fldCharType="begin"/></w:r>`, or `<w:fldChar w:fldCharType="end"/><w:t> of</w:t>`
in one run. An insertion at that text's edge (`InsertTextAtBoundary`) resolves to the whole run, and stepping out of
the field from a run that holds a field character carried the text to the field's far side, or past the end
character to the end of the run's text (`Page 7X`, `Page 7 ofY`, whether an agent or the editor sent the edit). The
run is now cut at the boundary (`CutRunBefore`, which `PlaceBesideFieldMark` shares) when the boundary is outside
every field, inside the insertion's one undo step, and the text goes on its own side. Stepping out of a field counts
every field character of a run (`FieldEndAfter`, `FieldBeginBefore`): they read only each run's first, so in a
generated "Page X of Y" whose `<w:fldChar end/><w:t> of </w:t><w:fldChar begin/>` is one run, text typed after the
NUMPAGES result went inside it. An edit that takes all of a field's text (a deletion, or a replacement whose text goes
before the field: the span starts before the field's text, or in its code and reaches past it) takes the whole field: its code and field
characters go too, or under tracking are marked deleted, so rejecting brings the field back (`WholeFieldsIn`,
`RemoveWholeFields`). Left behind, the emptied field showed its result again at the next field update: a deleted page
number came back. A field holding anything besides its text, code, nested fields and markers (a comment or note
reference, a picture, an equation, a permission range, a tracked or formatting change, a simple field, a form field)
keeps its field, and only its text goes, as before: taken whole, it would lose what it holds, or under tracking leave
its characters deleted on both sides of it, two revisions that review can restore one at a time. A bookmark in the
result is a marker and stays where it was when the field goes. A replacement written into a field's result, or wholly
in its code, keeps the field, as a link's display text or a form field's value must; a form field is never taken; and
a field in another field's code, also one begun in an earlier paragraph, is edited in place. Simple fields
(`w:fldSimple`) are edited as before.

Known limits:

- A nested field is not recalculated: in a paginated header `{ IF { PAGE } > 1 "Later" "First" }` shows its
  cached result on every page, where Word recalculates it for each page.
- A nested result that spans paragraphs (a merged address with a paragraph mark in an IF's code) still
  splits the outer field's paragraph in two; what Word shows for such a code is not established here.
- Whether Word reads an unquoted nested result that holds a space (`HYPERLINK { MERGEFIELD Url }` merging
  `my file.pdf`) as one address is not established; Docxodus reads it as one.
- Not covered: text in a `w:t` placed directly in a field's code outside any nested field, and fields in the
  comments part.
- A replace-all that deletes a field's text in pieces (`ReplaceTextRange` deleting each `7` of a page number `77`)
  leaves the emptied field, as before: no one piece holds all of its text.
- A paragraph that is all code (inside a field begun in an earlier paragraph whose result is in a later one)
  shows nothing. The converter marks it `data-docx-field-code` in an editor's HTML (from the field annotations,
  `ReadRenderableFields`: a paragraph's annotation is the field state where it starts, so an empty paragraph in the
  code is marked too; a field left open has no code region, and text written directly in a field's code shows, so
  neither marks one). The editor refuses text put there (typing, Tab, Enter, a picture, a selection replaced from
  there), as it went into the field's code (#1886). It stays editable, so joining it with a neighbour or a selection
  across it acts as for any paragraph.
- A field pasted into the editor as HTML with no plain text alongside pastes nothing: the editor reads only a
  paste's plain text when its HTML holds a field marker, and never inserts clipboard HTML.
- In the editor, an atom's result is not editable in place, as a stamped reference's is not. A link built from a
  merged address is no atom (#1899): its display text is edited in place, after the hidden code markers that count
  the address. Removed alone, a marker would take its part of the address from the field's code, and the browser
  removes an empty element with the text beside it (a word deletion, a selection from before the link or from the
  paragraph before). So the editor records each link's markers when it commits a block and, before reading the
  next edit, puts back at the link's start, in their order, the markers of a link that still shows text; across
  paragraphs, the parts of the selection beside the markers are replaced and the markers kept, unless it starts at
  the display text's start and so holds all the link shows. Deleting all of the display text removes the link's
  field whole, unless it holds a note citation: then the session keeps the address, and a list item, which is not
  shown again after a commit, gets the markers back where the paragraph as the session renders it has them. The
  text alone cannot place them: with `#harbor` typed right before a link to `#harbor`, either place reads
  `#harbor#harbor`, and a marker put before the typed text sent the next edit of that text into the field's code.
  Nor can the markers alone: before a link to the same address that still shows text, the render's first marker reads
  as that link's, so of a marker the page shows and a link's dropped ones that could each come next, the one first in
  the paragraph as last committed does. Text typed at the very start of the display text, or between two markers, goes into the link, after
  the markers, where Chromium types before an ordinary link's start. Backspace, Delete and Enter beside the markers
  act past them, so Enter at the display text's start splits before the link; as for any HYPERLINK field, Enter
  inside the display text is refused, since the split would cut the field. They do not act past a note citation that a
  link before still shows: Backspace or Delete beside it does nothing, as beside a note's number, where Chromium's own
  deletion of a citation between two links' markers took the second link and the rest of the paragraph. (Taking the
  citation's box from the page alone hid a citation the saved document keeps, and the editor, which numbers the page's
  citations by the session's notes in order, then gave the citations after it the notes before theirs.)
  A hidden comment marker they do act past. Chromium composed an IME's first text
  twice right after an empty non-editable element with text before it, so the editor gives each empty field box an
  empty child element, after which it composes once. Still: from just before the link one ArrowRight passes the
  markers without moving the caret visibly, and Shift+ArrowLeft at the display text's start selects nothing.

Tests: `Docxodus.Tests/WmlToHtmlConverterFieldInstructionTests.cs`,
`Docxodus.Tests/WmlToHtmlConverterFieldCodeEditorTests.cs`, `npm/tests/editor-field-code-atom.spec.ts`.

## Text after a link that ends after its right tab (#1877)

A right tab aligns the text up to the paragraph's next tab or break. When the tab sits inside a link
(a `w:hyperlink`, or a HYPERLINK field's result) and the paragraph's text goes on after the link, part
of that text is outside the link:

```xml
<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>             <!-- right dot-leader stop at 9350 -->
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText xml:space="preserve"> HYPERLINK \l "_Toc1" </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>Entry</w:t></w:r><w:r><w:tab/></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
  <w:r><w:t>12</w:t></w:r>                                  <!-- after the link -->
</w:p>
```

The converter draws a right tab as a box that holds the text before and after the tab and ends on the
stop, so the browser's glyph widths go to the tab. A box inside the link cannot hold the text after the
link, so it ends before the stop by that text's width, as the converter measures it; the text then
follows the box. Positions are glyph right edges in points from the left margin (Letter, one-inch
margins, Liberation Serif 11pt), the stop at 467.5pt, or 490pt past a 432pt line end where noted.
LibreOffice updates each `PAGEREF` to the page its bookmark lands on, so it shows `1` where the cached
result, which Docxodus shows, is `12`.
"Fonts measured" is the converter with the document's fonts available; "estimated" is the converter
without them, where it estimates every character's width, as the browser build does.

| Case | LibreOffice 25.8.7.3 | Docxodus, fonts measured | Docxodus, estimated |
|---|---|---|---|
| `Entry⇥` in the link, `12` after it | `12` ends 467.6 | 467.5 | 465.3 |
| `Name⇥Value` in the link, ` more` after it | ` more` ends 467.6 | 467.5 | 459.8 |
| ` followed by a long run of text` after the link | — | 467.5 | 397.0 |
| Stop past the line end: `Entry⇥` in the link, `12` after it | `12` ends 490.1 | 490.0 | 487.8 |
| Stop past the line end: `Entry⇥12` in the link, ` more` after it | ` more` ends 490.1 | 490.1 | 480.1 |
| Title wrapping to three lines, `12` in the link, ` more text` after it | title lines at full width; `1` ends 423.0 and ` more text` 467.6, both on the last line | `12` ends 422.9 on the last line, but every title line wraps short and ` more text` (422.9–467.5) is drawn beside the first line | no box, as before this change: in flow HTML the title runs as wide as the window (one 946pt line in a 1280px window), with `12 more text` at the start of the next line (0–55.6) |
| Title wrapping, stop past the line end, `12` in the link, ` more` after it | title wraps at the line end (432); `1` ends 464.8 and ` more` 467.5–490.1 on the last line | `12` ends 464.7 on the last line; ` more` (406.7–432.0) beside the first line | `12` ends 457.0 on the last line; ` more` (399.0–424.3) beside the first line |

Without fonts the box is short by the estimate's error for the text after the link, which grows with
that text: the fixed-width tab it replaces was short by about as much. Hidden text (`w:vanish`), web-hidden
text outside paginated HTML, deleted text that is not shown and spaces that end the line take no
room, because the browser does not draw them there; the tab widths count them, so only the text that
shows is taken off the box.

Where the stop lies past the line end, a box that reaches the stop hands the overhang back to the line
with a negative right margin so the line does not break before it. A box ending short of the stop
cannot hand it back too, or the text after the link would start the overhang early and run over the
leader, so such a tab keeps the fixed-width tab. A wrapping title keeps its box even then: without it
nothing wraps the title at the line end in flow HTML, and the text after the link, beside the title's
first line, is clear of the leader on its last.

Known limit: a wrapping title's box narrows by the text after the link on every line, not only the
last, and that text, outside the box, sits on the line where the box begins, beside the title's first
line.

Code: `ConvertAlignedTabRuns` and `WidthOfShownTextPast` in `Docxodus/WmlToHtmlConverter.cs`. Tests:
`Docxodus.Tests/WmlToHtmlConverterFieldLinkTabTests.cs`.

## A tab on the line a line break starts (#1961)

A line break (`w:br`, or `w:cr`) ends a line inside a paragraph; a tab after it is measured from the start of the line it
starts:

```xml
<w:p>
  <w:r><w:t>Line one</w:t></w:r><w:r><w:br/></w:r>
  <w:r><w:tab/></w:r><w:r><w:t>two</w:t></w:r>            <!-- default stops every half inch -->
</w:p>
```

The converter draws a tab as a box that holds the text before it and the tab and ends on the stop, so the browser's glyph
widths go to the tab. Before #1961 that text reached back across the break: the box held both lines, with the break
inside it, so the tab and the text after it were drawn beside the first line. The tab's width was already measured from
the start of the second line. Letter, one-inch margins, positions in points from the page's left edge:

| | LibreOffice 25.8.7.3 | Docxodus before | Docxodus after |
|---|---|---|---|
| `two` | on the second line, from 107.6 (72 + one 36pt stop) | on the first line, after a box holding both lines | on the second line, after a half-inch tab |

Text before a tab that a break ends a line of is now laid out in normal flow, as text that wraps before a tab is (#891,
`TransformElementsPrecedingTab`), and the tab follows it at its measured width. A link's tabs already did this
(`ConvertLinkTabs`), and the aligned-segment path (`ConvertAlignedTabRuns`) leaves a run holding a break to these paths.
In the editor, the box put the last character of the paragraph on its first line, so ArrowDown from that line took it for
the paragraph's last and went on to the next paragraph.

## A substitute font's lines: the declared font's height, not its own

Word sets single-spaced lines at the font's own line box: ascender, descender and line gap from its `hhea` table. When
the font is missing and a free one stands in, the letters may be as wide as the original's and the lines still not as
high. The difference repeats on every line and moves the page breaks.

```xml
<w:p>
  <w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr>
  <w:r><w:rPr><w:rFonts w:ascii="Cambria" w:hAnsi="Cambria"/><w:sz w:val="22"/></w:rPr><w:t>…</w:t></w:r>
</w:p>
```

11pt text without the declared fonts installed, in points per line. Docxodus had Carlito, Caladea and the Liberation
fonts; LibreOffice took whatever fontconfig gave it.

| Declared font | The font's own line | LibreOffice 24.2 | Docxodus before | Docxodus |
|---|---|---|---|---|
| Cambria | 12.90 | 12.65 (Caladea) | 12.65 (Caladea) | 12.90 (Caladea) |
| Aptos | 13.43 | 13.3 (Inter) | the generic font's | 13.43 (Liberation Sans) |
| Segoe UI | 14.63 | 13.3 (Inter) | the generic font's | 14.63 (Carlito) |
| Georgia | 12.50 | 12.8 (DejaVu Serif) | the generic font's | 12.50 (Caladea) |
| Calibri, Arial | 13.43, 12.65 | the same | the same | the same: Carlito and Liberation Sans share the original's line box |

The substitution table states the declared font's line box where the substitute's differs, and the export writes it into
the substitute's `@font-face` rule. Letter widths cannot be copied that way. For most pairs that do not share them, the
table scales the substitute so that lines of English text are as wide on average. A few similar designs are used as they
are: Calibri Light in Carlito, Century Gothic in URW Gothic, Book Antiqua in P052, Aptos Mono in Liberation Mono and
Verdana in DejaVu Sans. Single lines still differ, so some paragraphs break elsewhere, and the report says so with
`font_metric_mismatch`.

A missing font can have an alternate in the font table (`w:altName`, ECMA-376 Part 1, 17.8.3.1). Faces with the missing
font's own widths come first, then the alternate and faces with its widths, then the approximations. A face reached
through the alternate gets the alternate's line height and width.

Code: `FONT_SUBSTITUTION_CONTRACT` in `npm/src/font-contract.ts`, `substituteAdjustment` in `npm/src/font-runtime.ts`.
Tests: `npm-export/tests/font-directory.test.mjs` ("text in a substitute keeps…"), `npm-export/tests/fonts.test.mjs`.

## Page gutter and facing pages: the gutter joins the margin at the binding, and even pages swap theirs

```xml
<!-- document.xml -->
<w:pgMar w:top="1440" w:right="1080" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="720"/>
<!-- settings.xml -->
<w:mirrorMargins/>
```

Both were ignored: the text of a bound document started at the plain left margin and its lines were too long by the gutter.
The rules now (ECMA-376 17.6.11, 17.15.1.50 and 17.15.1.57):

- The gutter is added to the left margin, with `w:rtlGutter` in the section to the right one, and with `w:gutterAtTop` in
  the settings to the top one, whatever the section says. A document with `w:mirrorMargins`, `w:printTwoOnOne`,
  `w:bookFoldPrinting` or `w:bookFoldRevPrinting` is bound at the side in any case. A gutter that leaves no room for text is
  not counted.
- With `w:mirrorMargins`, `w:left` is the inside margin and `w:right` the outside one. They trade places on even pages, the
  gutter with them. The page's own number decides which pages are even, as it does for even headers.

Letter paper, 72pt margins but 54pt at the right, a 36pt gutter. Left edge of the text, right edge of a right-aligned
paragraph, and top of the first line, in points:

| Document | LibreOffice 24.2 | Docxodus before | Docxodus after |
|---|---|---|---|
| gutter | 108 / 558 / 74 | 72 / 558 / 74 | 108 / 558 / 74 |
| `w:rtlGutter` | 72 / 522 / 74 | 72 / 558 / 74 | 72 / 522 / 74 |
| `w:gutterAtTop` | 72 / 558 / 110 | 72 / 558 / 74 | 72 / 558 / 110 |
| `w:gutterAtTop`, top of the header | 74 | 38 | 74 |
| `w:mirrorMargins`, odd page | 108 / 558 / 74 | 72 / 558 / 74 | 108 / 558 / 74 |
| `w:mirrorMargins`, even page | 54 / 504 / 74 | 72 / 558 / 74 | 54 / 504 / 74 |

Word was not measured. LibreOffice goes by the physical page where numbering starts at 2, and moves the text of a
`w:mirrorMargins` document down for `w:gutterAtTop` on odd pages only; Docxodus follows the rules above in both cases.
Folded and two-on-one printing itself is not laid out.

Code: `PageDimensions.FromSectionProperties` in `Docxodus/WmlToHtmlConverter.cs`, `mirrored` in `npm/src/pagination.ts`.
Tests: `PageGutterTests`, `npm/tests/mirror-margins.spec.ts`, `npm/tests/export-page-gutter.spec.ts`.

## Page borders: a distance from the paper is to a line's outer edge, and one from the text to its inner edge

```xml
<w:sectPr>…
  <w:pgBorders w:offsetFrom="text">
    <w:top w:val="single" w:sz="8" w:space="4" w:color="FF0000"/>
    …
  </w:pgBorders>
</w:sectPr>
```

`w:pgBorders` (ECMA-376 17.6.10) used to be left out. Every page of the section now gets the lines, by these rules:

- `w:offsetFrom` is `text` when omitted. `w:space` then lies between the text margin and the line. With `page` it lies
  between the paper's edge and the line. Neither counts the line's own width.
- Placed from the text, the borders go around the header and footer of the page, which may be closer to the paper than the
  margins are. `w:bordersDoNotSurroundHeader` and `w:bordersDoNotSurroundFooter` in the settings part (17.15.1.15 and
  17.15.1.14) leave them outside.
- `w:display` keeps the borders to the section's first page or to all others, and `w:zOrder="back"` puts them behind the text.
- A side without a line leaves its neighbours to end at the text margin.
- A double border is two lines of the stated size, one size apart, the second inside the first.

Letter paper, one-inch margins, header and footer half an inch from the paper, 12pt Liberation Serif. The middle of the
top and left lines and the ends of the top line, in points from the paper's top left:

| Fixture | LibreOffice 24.2 | Docxodus |
|---|---|---|
| 24pt from the page, 1pt line | 24.5 / 24.5, 24 to 588 | the same |
| 24pt from the page, 6pt line | 27 / 27, 24 to 588 | the same |
| 4pt from the text, 1pt line | 67.5 / 67.5, 67 to 545 | the same |
| 4pt from the text, header and footer | 31.5 / 67.5, 67 to 545 | the same |
| the same, with the "do not surround" settings | 31.5 / 67.5 (ignored) | 67.5 / 67.5 |
| 24pt from the page, 1.5pt double | 24.8 and 27.8, 24 to 588 and 27 to 585 | the same |
| only a top border, 24pt from the page | 24.5, 72 to 540 | the same |
| `w:display="firstPage"`, two pages | both pages (ignored) | the first page |

Word was not measured. The two rows where LibreOffice ignores a setting follow the standard's text for it.

**Not covered.** Art borders (`w:val="apples"` and the like) need pictures the document does not carry. `w:shadow` and
`w:frame` are ignored, and wave, emboss and engrave lines are drawn plain. Continuous HTML has no pages to frame.

Code: `PageBorderAttributes` in `Docxodus/WmlToHtmlConverter.cs`, `npm/src/page-borders.ts`. Tests: `PageBorderTests`,
`npm/tests/page-borders.spec.ts`, `npm/tests/export-page-borders.spec.ts`.

## Floating tables: the table stands at its place and the text goes around it

```xml
<w:tbl><w:tblPr>
  <w:tblpPr w:horzAnchor="margin" w:vertAnchor="page" w:tblpX="401" w:tblpY="3001" w:bottomFromText="180"/>
  …
</w:tblPr>…</w:tbl>
<w:p>…</w:p>   <!-- the paragraph the table belongs to -->
```

`w:tblpPr` (ECMA-376 17.4.57) places a table by an offset or an alignment from the text, the margins or the page. The
converter used to lay such a table out where the file has it, at the column's left edge. Rules, and where each comes from:

- An omitted `w:vertAnchor` means the margin, and an omitted `w:horzAnchor` the text column. A stored offset is one twip
  more than the real one. Word ignores `w:tblpPr` when it is empty, when the table is in a text box, note or comment,
  and when all it says is "at the text's left edge" (`w:tblpX` and `w:tblpY` 0, `w:horzAnchor` text, `w:vertAnchor` not
  text). (MS-OI29500 2.1.162.)
- The horizontal offset places the table's edge in compatibility mode 15 and its first cell's text before that. An
  alignment places the whole table, also when it is wider than the frame. `w:jc` and `w:tblInd` do not count.
- With facing pages (`w:mirrorMargins`) the frames are those of the page the table stands on: one placed from the paper is
  at the same place on both, and `w:tblpXSpec="outside"` is the right side of an odd page and the left side of an even one.
- With `w:vertAnchor="text"` the offset starts where the content before the table ends, its space after included.
- Text that fits above the table, less `w:topFromText`, stands above it, line by line. The rest goes on below it, after
  `w:bottomFromText`. A table placed above text that comes before it in the file pushes that text below itself.
- The table goes to the page its paragraph starts on, and splits at the end of the body.

Two-row tables as wide as the text, 12pt Liberation Serif, Letter paper with one-inch margins. Text baseline tops, in
points from the paper's top, or left edges for the horizontal rows:

| Fixture | Measured | LibreOffice 24.2 | Docxodus before | Docxodus after |
|---|---|---:|---:|---:|
| `w:tblpX="400"` from the margin, mode 15 | first cell's text, left | 97.2 | 77.6 | 97.6 |
| the same, mode 14 | first cell's text, left | 91.8 | 77.6 | 92.2 |
| `w:tblpXSpec="right"`, 450pt table | first cell's text, left | 95.5 | 77.6 | 95.6 |
| `w:tblpXSpec="center"`, 540pt table | first cell's text, left | 41.5 | 77.6 | 41.6 |
| 20pt below the text | next paragraph's first line / first row / second line | 86.3 / 106.8 / 135.4 | 115.3 / 86.8 / 128.8 | 86.1 / 107.1 / 135.6 |
| 150pt down the page, twelve lines before it | first row / the sixth line | 151.0 / 179.6 | 238.3 / 141.6 | 151.3 / 179.8 |
| bottom of the margins | next paragraph's first line / first row | 86.3 / 691.9 | 115.3 / 86.8 | 86.1 / 692.1 |

Word was not measured for this table. LibreOffice is no guide for a table placed in the bottom margin: it hung on one
such file and spread the rows of others over three pages. The export prints a table that lies wholly in the top or bottom
margin there, and it takes no room from the text. One that cites a note stays in the text instead, where the note's room
is counted. One that starts in the body and ends in the bottom margin splits at the body's end. If it is aligned to the
paper's foot (`w:vertAnchor="page"`, `w:tblpYSpec="bottom"`), or no row of it ends above the body's end, it stands whole at
its place while it fits the paper, and the page's text ends above it.

**Not covered.** Text never stands beside a floating table, as it does in Word where at least an inch is free there; it
goes on below. `w:tblOverlap="never"` is not read: in the body tables never overlap, but two given the same place in a
margin overprint. A table in a cell, in several columns, with `w:tblpYSpec="inline"`, or after a note cited on its page
stays in the order of the file, as do the vertical place of a table in a header or footer, and all tables in continuous HTML and the page view.

Code: `FloatingTablePosition` and `StampFloatingTablePosition` in `Docxodus/WmlToHtmlConverter.cs`,
`alignFloatingTables` and `placeFloatingTable` in `npm/src/pagination.ts`. Tests: `FloatingTablePositionTests`,
`npm/tests/floating-tables.spec.ts`, `npm/tests/export-floating-tables.spec.ts`.

## Rejecting a moved table whose copy was deleted

```xml
<w:p>…<w:moveToRangeStart w:id="5" w:name="move1"/>…</w:p>   <!-- the paragraph before the table -->
<w:tbl>…
  <w:tr><w:trPr><w:del w:id="3"/></w:trPr><w:tc>…
    <w:p><w:pPr><w:rPr><w:del w:id="4"/></w:rPr></w:pPr>
      <w:moveTo w:id="2"><w:del w:id="1"><w:r><w:delText>cell</w:delText></w:r></w:del></w:moveTo></w:p></w:tc></w:tr>
  <w:moveToRangeEnd w:id="5"/>
</w:tbl>
```

A row can be marked inserted or deleted, but not moved. The rows of a moved table are marked `w:ins` at the new place. In the
Word documents `TestFiles/RA001-Tracked-Revisions-01.docx` and `-02.docx` that copy was deleted later, and its rows and
cell paragraphs carry only `w:del`: nothing on the row says that it was not there before. The move's range is the only record.

| Rejecting every change | The copy | Source |
|---|---|---|
| `RevisionProcessor` | gone: everything inside the destination range goes, except content the move did not bring | whole |
| `DocxSession` before #2025 | an empty table: the deletion was rejected, which keeps the row, and the move, which took its text | whole |
| `DocxSession` now | gone | whole |
| LibreOffice 24.2 | an empty table | whole |
| Word | not captured | |

`DocxSession` resolves each revision on its own, so the rows go with the move whether its deletion is decided first,
later or not at all. Accepting the move and rejecting the deletion keeps the copy with its text.

The range has to be around the rows. One that starts or ends in a cell of the same table can also be text moved into empty rows
that were there, so those rows stay. This includes rows moved into another table if the range starts in the cell above them, where
`RevisionProcessor` removes them. A move with only a destination is no move to the session, and its rows stay.
So does a row holding text that a second move brought from elsewhere: that move is still to be decided. If every change is
rejected, that row stays empty.

Code: `RowsTheMoveBrought` in `Docxodus/Internal/RevisionOps.cs`. Tests: `DocxSessionRejectMovedTableTests`.

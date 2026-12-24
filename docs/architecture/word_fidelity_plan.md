# Word fidelity: a plan for the worst-scoring documents

*Status: proposal. Measured 2026-12-24 at commit `bdbc40d`, after v17.3.0.*

This plan says where Docxodus output differs most from Microsoft Word, why, and which general rules
would close the gap. The evidence comes from
[neurotic_docx_bench](https://github.com/jandira-tech/neurotic_docx_bench) (edition 2026-12, commit
`0a546d0`), the benchmark behind benchmarks.law. It scores each page against Word's own PDF.

## Summary

- **DOCX to PDF is our weak track.** We score 58.8 mean and 55.4 median. The two leaders average 79.0.
  Redlining is strong: 71.4 mean and 81.2 median, where Word's own compare scores 85.1.
- **The published PDF score is a 17.1.0 baseline that matches `main` on word positions.** On 141 documents
  rendered with both versions, `main` places every word identically in 140. Appearance can differ, because
  17.3.0 changed revision colours and table change bars.
- **Position decides the score.** Where at least 95% of words sit within 3pt of Word's, we average 81.
  Where fewer than half do, we average 49, and that is 58% of the sample.
- **Three causes make up 69% of the gap to the leaders:** fonts we have no matching face for, blocks that
  start in the wrong place, and justified lines that break differently.
- **Fixing the tail moves the median most**, because scores form two clusters. If a quarter of the badly
  placed documents scored like the well-placed ones, the sample mean would go from 59.5 to about 64 and
  the median from 57 to about 67. At half, about 69 and 75. These are simulations, not forecasts.

**Also in the benchmark.** The hostile-input track is covered in item 6. Our lowest published PDF score is
the separate react-docxodus-viewer package, at 51.0 mean. It uses Docxodus to render, so the converter
fixes may help it, but it was not diagnosed here.

## What counts as an acceptable change

Every change must pass all five checks. One that fails is dropped, however many points it is worth.

1. **It can be stated without naming a document.** The rule refers to OOXML, a Word setting or font
   data. It never refers to text, a file, a producer or a corpus.
2. **It has a source.** That is the ECMA-376 or MS-OE376 text, or Word's behaviour on fixtures we
   author ourselves.
3. **It holds in Word for Mac and Word for Windows.** Where they disagree, we chase neither.
4. **It helps documents nobody tuned on.** The gain must also appear in the check set (see
   [Measuring progress](#measuring-progress)).
5. **It has control cases.** Fixtures beside each reproducer show that nearby markup does not change.

### Already rejected by these checks

| Idea | Why not |
|---|---|
| Hide comment balloons | Word for Mac omits them in one family of 28 commented documents. Word for Windows draws them in all 121. |
| Match the author colour Word picked | The same file gets different colours on Mac and Windows. It depends on the Word session, not the document. |
| Move commented pages up 3.8pt | We match Word for Windows to 0.3pt. The offset exists only on Mac. |
| Reshape tracked changes for the benchmark's "reject" check, where we score 64% | The library it uses only finds revisions directly under a paragraph, and misses those inside links and content controls. Our own check found reject correct in 982 of 989 pairs. The fix belongs upstream. |
| "Correct" the ±0.3pt line steps in 12pt text | They average to zero. Word and Chromium snap to different pixel grids. |

## Where the points are lost

We rendered a random sample of 409 of the 1000 PDF documents and compared every word's position with
Word for Windows. Each document is counted once, under the **first** place its layout leaves Word's.
"Gap" is how far we trail the average of the two leaders (docx-editor best-effort and docx4j
configured), spread over the whole sample. The rows add up to the full 19.5 points.

| First difference | Documents | Ours | Leaders | Gap | Work item |
|---|---:|---:|---:|---:|---|
| Word widths or line height of an uncovered font | 122 | 54.2 | 73.5 | 5.8 | 2 |
| A block starts in the wrong place | 85 | 48.7 | 74.6 | 5.4 | 1 |
| Justified spacing or a line break | 36 | 57.6 | 84.2 | 2.4 | 3 |
| None: words in place, but drawn differently | 90 | 79.6 | 89.9 | 2.3 | 4 |
| Table, empty paragraph or paragraph spacing | 23 | 58.2 | 79.0 | 1.2 | 5 |
| Text after a tab, in a cell or centred | 20 | 65.7 | 85.2 | 1.0 | 1, 5 |
| Text missing, added or reordered | 18 | 53.4 | 71.9 | 0.8 | 1, 6 |
| Page break | 10 | 47.7 | 76.3 | 0.7 | after 1 to 3 |
| Too large to compare | 5 | 49.0 | 55.8 | 0.1 | |

Against Word for Mac, which the published score uses, the same three causes lead. Placement comes first
there (7.7 points) and fonts second (4.2), partly because of the Mac-only offset rejected above.

A first difference is where the drift starts. Fixing it can expose another one further down, so the gap
column is the most an item could return, not what it will return.

## Work items: PDF

### 1. Put blocks where the document says

**Rule.** A block with a stated position is placed from its stated reference frame. It affects other
text only as its wrap setting says.

**Evidence.** Of the 85 documents where a block starts in the wrong place, 63 (74%) contain a positioned
object: an anchored drawing, text box, floating table or frame. In the rest of the sample it is 72 of 324
(22%). In 47 of the 85, the layout is wrong from the start.

| Object | Today | Change |
|---|---|---|
| Floating table (`w:tblpPr`) | Only the space above and below is read, so the table sits in normal flow. 45 of 1000 documents, mean 41.2, the lowest of any common construct. | Place it by `tblpX`, `tblpY`, their anchors and alignment |
| Anchored picture or text box | In four documents checked by eye, a picture was offset, a picture pushed text aside, header logos were squeezed, and a text box moved to page 2 and left page 1 blank | Write one fixture per reference frame and wrap type, compare with Word, then fix `npm/src/pagination.ts` |
| Tab stop | The WASM build picks the stop from guessed character widths (`MetricsGetter.EstimateTextWidth`, 0.25 to 0.85 em). 127 of 1,207 tabs are more than 3pt out. | Send the stops to the browser and choose there, using the font actually drawn |
| Page border (`w:pgBorders`) | Not drawn. 10 of 1000 documents, mean 48.3. | Draw it in the page box |

**Not explained yet.** 22 of the 85 contain no positioned object. Diagnose those before coding for them.

**Done when** authored fixtures cover each frame, alignment and wrap type, with positions within 1pt.

### 2. Lay text out with the right font measurements

**Rule.** Replacing a font must not change the layout. Use the real face if it is installed. Otherwise
use one with the same widths. Otherwise keep the original's line height and report the difference.

**Evidence.** Where Word used only fonts we cover, our median is 66. Where it used any other font, it is
48. Segoe UI, Aptos and Verdana account for most of these cases, and Aptos is Word's current default.
Line height is also wrong: per line, Aptos is 0.6pt short, Verdana 0.7pt and Segoe UI 1.6pt.

**Test this before building it.** Two facts argue for caution:

- The benchmark's authors tried Word's own Latin fonts on 39 documents and saw no gain (53.91 against
  53.94). We do not know how many of the 39 used an uncovered font.
- Those documents are harder for everyone. The leaders also drop about 13 points on them, and we trail
  the leaders by 19 to 20 points with or without covered fonts.

So the first step is to repeat that test only on documents that use an uncovered font, with those fonts
installed. If words in place does not rise clearly, stop after the first two changes below.

**Change, in order.**

1. **Recommend `--use-local-fonts`.** It was already in 17.1.0 but is off by default, and the benchmark
   did not use it. Its authors asked us which font setting to use. Consider making it the CLI default. The
   library should stay opt-in, because its output has to be reproducible.
2. **Do not count unused fonts.** `--font-directory` counts every file against the 128 MB limit, so
   Word's 516 MB font folder is refused. Read the names first and count only the faces a document uses,
   as local discovery already does.
3. **Extend the substitution table** (`npm/src/font-contract.ts`, six entries today). Candidates are
   Selawik for Segoe UI, Gelasio for Georgia, Liberation Sans Narrow for Arial Narrow and URW Gothic for
   Century Gothic. Mark a pair `metricCompatible` only after a test compares widths across the character
   set. We know of no free match for Aptos or Verdana.
4. **Carry line-height data for other common fonts**, applied with `ascent-override`,
   `descent-override` and `line-gap-override`. Check the licensing of any bundled measurements first.

**Done when** no substituted font with line-height data moves a line by more than 0.25pt, and every other
substitution appears in the render report.

### 3. One line-breaking model for every paragraph

**Rule.** In documents using Word 2013 or later layout (`compatibilityMode` 15 or higher), a justified
line may shrink its spaces to fit another word.

**Evidence.** Word's spaces were narrower than natural on 25% of full justified lines in these documents
(26% in Word for Windows), against 11% in older modes. LibreOffice added the same behaviour for Word
compatibility ([tdf#119908](https://www.libreoffice.org/bugzilla/show_bug.cgi?id=119908)).

**Change.** `npm/src/word-text.ts` already does this, but `planCondensedLines` skips a whole paragraph if
it contains a curly quote or dash, a hyphen or slash, a tracked change, a tab, a field, a comment or
adjusted letter spacing. At least one of these applies to 425 of the 649 missed lines we traced (65%).
Replace the exceptions with one model that treats inline content as pieces, each with a width and a
possible break:

1. Accept tracked insertions and deletions, and every character whose width can be measured.
2. Add Word's break opportunities after hyphens and slashes, pinned by authored fixtures.
3. Treat note references and inline pictures as fixed-width pieces. A field's result is ordinary text: it
   can wrap, so keep its own break opportunities, with a wrapping field as a control case.

Keep the safeguard that restores the browser's layout when the planned lines do not appear. The other 224
lines had none of these conditions and need their own diagnosis.

**Done when** fewer than 1% of justified lines with matching word widths break differently from Word.

### 4. Revision markup must not change layout

**Rule.** Showing a change adds colour, an underline or strike, and a bar in the margin. It adds no
characters and no width, and the revision colour replaces the text's own colour.

All of this is in `Docxodus/WmlToHtmlConverter.cs`.

| Defect | Evidence | Fix |
|---|---|---|
| A fully deleted paragraph gets an extra non-breaking space, which can add a line | `ParagraphHasInFlowContent` counts `w:t` but not `w:delText`, so the paragraph looks empty. 402 of 1000 documents have such a paragraph. | Count deleted text as content when deletions are shown |
| The text's own colour hides the revision colour | Word showed the text's own colour in 0 of 3,165 revised words on Mac and 0 of 3,175 on Windows. We did in 2,962 of 2,972. | Let the author colour win inside a revision |
| `w:bdr w:val="nil"` draws a box around text | Only `none` is treated as "no border". 28 of 1000 documents use `nil`. | Treat `nil` like `none`, as the table code already does |
| Underline and strike extend over spaces at the end of a line | Word stops at the last character. `w:ulTrailSpace`, the setting for this, is never read. | Do not decorate trailing spaces unless it is set |

**Prototype result.** The first three were tried together in a scratch build that is not part of this
change, on the 219 sampled documents they could affect:

| | `main` | Prototype |
|---|---:|---:|
| Words within 3pt of Word for Windows | 41.0% | 42.2% |
| Words within 3pt of Word for Mac | 36.7% | 38.0% |
| Documents with Word's page count | 183 | 187 |
| Revised words showing their own colour (48 documents) | 2,962 of 2,972 | 0 of 3,044 |

Against each Word version, 11 documents improved by more than 2 percentage points and one got slightly
worse. Against Word for Windows, three gained 30 points or more. **This is worth doing because it is wrong today, small
and safe, but it will not move the average much.** The colour fix changes appearance rather than position,
so only the benchmark's scorer can show its value.

### 5. Table and paragraph spacing

| Rule | Evidence |
|---|---|
| `w:tblCellSpacing` separates rows and cells | The renderer ignores it. 18 of 1000 documents, mean 42.5. |
| `outset` and `inset` borders use their stated width | We always draw 4.5pt. Word drew a stated 0.75pt line as 0.75pt, so our rows were 4pt too tall. 5 documents. |
| `afterAutospacing` works without `beforeAutospacing` | Those paragraphs are 9.2pt short. 3 sampled documents. |

These reach few documents, but each is a plain specification gap with a small fix.

### 6. Always return a document, or a clear refusal, in bounded time

**Rule.** One block that cannot be laid out must not cost the user every other page. Work must grow in
line with the size of the input, and input beyond a stated limit is refused with a message naming the limit.

**Blocks that stop a conversion.** Seven published conversions failed. Four of them convert here with both
versions, so those failures depend on the environment. Three still fail on `main`: a table taller than the
page, an image taller than the page, and a paragraph with no measurable position. In
`npm/src/export-browser.ts`, draw the block as Word does, or clip it, and report the block and page. The
render report must mark the output as incomplete, and a strict option keeps today's refusal.

**Hostile input.** The benchmark also runs malformed and malicious packages. We score 91.6 for conversion
and 80.8 to 94.2 for redlines, depending on the build. Every zero is a crash or a timeout. We reproduced
the causes on `main` with small files written for this purpose:

| Input | Result on `main` | Where |
|---|---|---|
| Fields nested 20, 200 and 1,000 deep | 3 s, 44 s, then a stack overflow. 2,000 unclosed fields also overflow. | `FieldRetriever.InstrText` rebuilds the text of every inner field at each level |
| Comparing 2,000 and 20,000 empty paragraphs with one paragraph | 2 s, then unfinished after 110 s (npm build) | `IrEditScriptBuilder.TryBuildStoryFinalMixedRegionOp` rescans the rest of the document from each block |
| Comparing a paragraph with 5,000 and 50,000 unknown attributes | 0.8 s, then 23 s (npm build) | Not located |

Make the first two linear, with an explicit limit on field depth like the existing one on XML depth
(`PartDepthGuard`). The browser build also loses points for refusing correctly without saying why, so its
errors should name the limit or the invalid part.

**Done when** each case has a test that doubles the input and checks that work grows no more than about
twice, and no input in the public track crashes or times out.

## Work items: redline

"Points" here is the average loss against Word's own compare over 1000 pairs.

### 7. Decide whose styles win

**Rule.** When two documents define the same style differently, a comparison must choose. We should state
our choice and offer the other.

**Evidence.** In 140 pairs we make the same text changes as Word but the result is formatted differently
(3.0 points). Our output starts as a copy of the original, so deleted text keeps its original look. Word
usually gives it the revised document's style: 82% of the time for alignment, 67% for font and 64% for
size, but only 47% for line spacing. We do not yet understand Word's rule for spacing.

**Change.** Add a setting to `DocxCompare`, then to the facade and each client, with two values: keep each
side's look (today's behaviour) and use the revised document's styles (Word's). Pin Word's rule with
authored pairs that differ in one style property at a time.

**This is a product decision, not only a score.** Our behaviour restores the original's look when a
redline is rejected, and Word's does not. For legal work that may matter more than matching Word. The
recommendation is to add the setting and keep today's default.

### 8. Match Word's paragraph boundaries

**Evidence.** The number of paragraphs differs from Word's in 186 pairs (5.6 points):

- In 53 pairs (1.6 points), Word puts deleted and inserted text in one paragraph where we write two.
- In 56 pairs (1.7 points), the difference is inside tables.
- The other 77 pairs (2.3 points) are not explained yet.

**Change.** Author small pairs for each case, state Word's rule, then change
`Docxodus/Ir/Diff/IrMarkupRenderer.cs` only if accepting and rejecting still restore both documents
exactly. Reversibility outranks similarity to Word. Fix the six pairs where reject is genuinely wrong first.

### 9. Slowest comparisons

**Evidence.** The median comparison takes 255 ms, but the slowest 1% take over 4.7 s and the worst takes
46 s. We sampled the call stack of the four slowest pairs. Two causes stand out:

- **Matching changed regions.** `IrBlockAligner.FillOneGap` scores blocks on one side against blocks on
  the other, so a large rewritten region costs the product of the two sizes. It dominated two pairs and
  appeared in a third.
- **Rewriting the document once per header or footer.** `BindHeaderFooterReference` in
  `IrMarkupRenderer.cs` saves the main document each time it links one. It appeared in three pairs and
  dominated one.

**Change.** Save the document once after all links are made. Then reduce the number of blocks compared,
without changing which match is chosen. The existing `benchmarks/docxdiff-stress` harness checks both
speed and identical output, so add a synthetic case of each shape there.

## Measuring progress

**A position check of our own.** Compare word positions in our PDF and Word's. Report the share within
3pt, line-break agreement and page count. The share within 3pt tracks the published score closely
(correlation 0.78 on 141 documents) and, unlike the score, shows where a page goes wrong. Build it beside
`npm/tests/visual-parity` and run it on authored fixtures in CI.

**Held-out documents.** 591 of the 1000 documents were never rendered for this diagnosis, only scanned
for constructs. Of these, 97 share a source with a rendered one, so the held-out set is the other 494.
Nobody opens one to debug it. Split it in two at random, by source:

- **Check set.** Scored on every pull request. A change that helps the working set but not this one is
  overfitted and is reverted.
- **Final set.** Scored only at the end of each step below, and never used to accept or revert a single
  change. Repeated decisions tune work to any set they use, so this one shows whether that has happened.

**Every pull request reports** the table below for the working and check sets, on both Word versions, and lists every
document that got worse. A drop of more than 2 points in any document needs an explanation.

| Working sample, against Word for Mac | Now | First target | Second target |
|---|---:|---:|---:|
| Documents with fewer than half their words in place | 58% | 43% | 29% |
| Mean score | 59.5 | 64 | 69 |
| Median score | 57 | 67 | 75 |

The targets are the simulation in the summary: a quarter, then half, of the badly placed documents
fixed. Reset them once the first two PDF items have been scored.

**Tests for each item.** Unit tests on the converter output (`Docxodus.Tests`), an isolated export test
that reads positions from a real PDF (`npm-export/tests`), and authored fixtures with controls in
[docx-fidelity-bench](https://github.com/JSv4/docx-fidelity-bench). Word findings go in
`docs/ooxml_corner_cases.md`.

## Order of work

| Step | What | Why here |
|---|---|---|
| 1 | Position check, check set and final set | Everything after it is judged by it |
| 2 | Item 4, and the font test in item 2 | One is nearly done. The other decides how much font work is worth doing. |
| 3 | Item 1, floating tables first | Lowest scores, and a clear specification to follow |
| 4 | Item 3, and the rest of item 2 if the test supports it | Next largest causes |
| 5 | Item 5, and the blocks that stop a conversion in item 6 | Small gaps and the zero scores |
| Alongside | Hostile input in item 6, and items 7 to 9 | Mostly a separate engine, so little conflict |

The WASM download is about 10 KB under its size limit (6,195,558 of 6,205,440 bytes in the prototype
build). Put layout logic in the TypeScript layer where possible.

## Limits of this evidence

- **We have no official score for `main` or the prototype.** Causes were measured on `main`, and scores
  are the published 17.1.0 ones. That is sound for PDF positions, but not for colour. For redlines, 192 of
  1000 outputs differ between the versions.
- **The position check is our diagnostic**, not the benchmark's scorer.
- **The environment differs from the benchmark's.** We used the same three font families, but on Linux
  with a different Chromium.
- **First differences are assigned by a script.** It gives the same row for both Word versions in 82% of
  documents, and most of the others involve the Mac-only offset or fonts missing on one platform.
- **The slow-comparison causes come from a few stack samples per pair**, not a full profile.
- **Leaders' scores are published results.** We did not rerun those tools, and their font setup may differ
  from ours.

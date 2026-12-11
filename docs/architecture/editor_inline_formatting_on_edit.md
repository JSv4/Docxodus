# Full-fidelity inline formatting on block edit

**Date:** 2026-06-18
**Component:** `npm/src/editor.ts` (`DocxEditor`)
**Status:** approved design, pending implementation plan

## Problem

When a block is edited in `DocxEditor`, the commit path re-serializes the block to
the markdown projection subset and rebuilds every run:

```
commitBlock / syncBlock → serializeInlineMarkdown(el) → DocxSession.ReplaceText(anchor, markdown)
```

The markdown subset expresses only **bold / italic / links**, so editing a block
**drops** underline, strikethrough, color, font size, font family, highlight, and
super/subscript from that block. The header comment in `editor.ts` documents this as
an MVP limitation. We want edits to preserve **all** run properties (full rPr
fidelity), not just the markdown-expressible ones.

## Why a re-serialize approach can't reach full fidelity

Reconstructing runs from the rendered DOM's *computed CSS* (Approach B, rejected)
cannot round-trip themed colors, exact half-point `w:sz`, `w:lang`, kerning/spacing,
complex-script properties, etc. The only way to guarantee **all** rPr survives is to
**never rebuild untouched runs**.

## Approach (chosen): minimal prefix/suffix-diff via `ReplaceTextAtSpan`

`DocxSession.ReplaceTextAtSpan(anchor, spanStart, spanLength, replace)` already:

- rewrites only the runs *inside* the span; runs outside are byte-identical
  (exact rPr preserved);
- drops the replacement text into the **first** spanned run with its `rPr` untouched
  (the "formatting-preservation contract" in `ApplyFragmentReplacement`), so typed
  text inherits the boundary run's formatting like Word / contenteditable;
- returns the **same** anchor (edits in place — no unid churn).

It is already exposed through every bridge layer: `DocxSessionBridge.ReplaceTextAtSpan`,
`DocxSessionOps.ReplaceTextAtSpan`, and npm `types.ts` (`ReplaceTextAtSpan` on
`DocxodusWasmExports`). **No .NET / WASM / npm-bridge changes are required** — the
change is contained to `editor.ts`.

### Commit algorithm

Replaces the `serializeInlineMarkdown → ReplaceText` call in **both** `commitBlock`
and `syncBlock`:

```
old = committedTexts.get(el)        // content text: list markers + bidi marks excluded
new = blockContentText(el)          // same offset space
if (old === new) return             // no-op

P = longest common prefix length (old, new)
S = longest common suffix length (old, new), capped so P + S ≤ min(old.length, new.length)
changedOldLen = old.length - P - S
newMiddle     = new.slice(P, new.length - S)

ReplaceTextAtSpan(handle, fullId, P, changedOldLen, newMiddle)
```

### Offset-alignment invariant

`blockContentText(el)` (list markers + injected bidi marks excluded — see the bidi fix
in commit `7a53439`) equals the session's flat run-text space, and `committedText` is
re-derived from the session-rendered HTML after each commit. Therefore the diff offsets
map directly onto `ReplaceTextAtSpan`'s span coordinates. This is the **same** invariant
`splitAtCaret` / `mergeWithPrevious` already depend on (`caretOffsetIn → SplitParagraph`),
so it is already assumed and tested. `committedText` is standardized to **content text**
(not raw `textContent`) at every site that sets it: `wireBlock`, `commitBlock`,
`syncBlock`, and the list-item branch of `commitBlock`.

The committed text is kept off the DOM, in the editor's `committedTexts` map, not in a
`data-committed-text` attribute (issue #1898): an attribute travels with a copy or drag the
browser makes itself, and a paragraph's text can hold a field's hidden code text, such as a
merged address. A field marker's counted text is kept off the DOM the same way, in the
editor's `FieldTexts` (`npm/src/field-text.ts`): the marker holds only a random key to it, and
the editor lets go of its texts when it closes. A marker is kept from the first task it is in the
editor's container, wired or not; when the ribbon moves a freshly opened document into its own
surface in that same task, the editor keeps every marker that moves. A whole-document mount, and
`close()`, keep what landed in the container that task at once, from the observer's pending
records, rather than in its callback after the task: a host can read the page in the task that
opened the editor, and a closed editor's observer runs no more.

### Edge cases

| Case | Handling |
|------|----------|
| **Pure insertion** (`changedOldLen === 0`) | Never pass a zero-length span (resolves to no runs → fails). Anchor a neighbor char: if `P > 0`, use span `(P-1, 1)` with `newMiddle = old[P-1] + newMiddle` (inherits the **left** run); if `P === 0`, use span `(0, 1)` with `newMiddle = newMiddle + old[0]` (inherits the first run). |
| **Empty paragraph → text** (`old.length === 0`) | No char to anchor → fall back to `ReplaceText(new)`. An empty block has no inline formatting to preserve, so zero fidelity loss. |
| **Select-all replace** (P = S = 0, whole span) | New text inherits the first run's rPr; old runs' formatting is gone — expected, since no text is untouched. |
| **Pure deletion** (`newMiddle === ""`) | Non-zero span, `replace = ""` — supported. |
| **List items / bidi paragraphs** | Unchanged: markers and bidi marks are already excluded from `blockContentText`, so they never enter the diff. |
| **Shift+Enter before content that holds no caret** | Before a field atom, a shown deletion, a note or comment reference or a deleted paragraph mark, Chromium's `insertLineBreak` writes a second break (a BR, or an LF in pre-wrap text) to hold the caret on the new line. `insertLineBreakAtCaret` swaps it for a direction mark (U+200E, U+200F in a right-to-left paragraph), which holds the caret, shows nothing and, like the converter's own marks, is left out of every offset and commit (#1912, #1914). Arrow keys, Backspace and Delete step past marks next to the caret first (`moveAcrossDirectionMarks`, `deleteAcrossDirectionMarks`), Backspace or Delete beside a break written as an LF removes it (`deleteAdjacentWhitespaceAtom`), and a deletion that leaves the line empty before such content puts a mark back (`restoreCaretHolder`), so the mark never takes a key. Text typed on that line joins the mark's node, before or after it. The mark stays there, because the browser's typing and undo record that node, and taking a character out of it under them breaks the next Shift+Enter and the browser's own undo. A commit leaves out the holder's mark wherever it is in the node, and a copy or cut of a selection holding it goes through the editor's own clipboard payload, which leaves it out (`withoutCaretHolderMarks`, #1933). That payload's root is inline for a selection within one block: under a block root, a paste read its line breaks as spaces. Break-only content of a paragraph that was empty goes in as a span insertion: as markdown its lone break was lost. At the paragraph's end before fields that show nothing, the extra break is removed instead (#1898). |
| **Pasted rich text, a drop, a host's `insertHTML`** | The browser's own paste puts markup in the block: `<b>`, `<a href>`, styled spans, `<img>`. The text goes in through the span path like typed text, taking the run beside it. Then `commitInsertedMarkup` reads, for the inserted text (`insertedRange`, never inside a surrogate pair) that sits in an element the block did not hold at its last commit (`committedElements`), the bold and italic the page shows, compares them with the session's runs (`GetFormatting`) and applies the difference; adds its links (`pastedLinkTarget`: a web or mail address, or a bookmark when the browser resolved the link against the host page; an address counts as the one already there however it is escaped, `sameAddress`); and inserts the new pictures first to last at the size the page shows (`InsertImage`). It is one undo step with the text; a part the session refuses is reported and the text stays. Text in elements the block already held (typed text, even at a run boundary) is left to the run beside it. A pasted picture the session cannot insert is taken out as the paste lands (`dropPicturesFromElsewhere`), and a list item that took a paste is redrawn after the commit (#1911). A paragraph that was empty is rewritten from markdown instead, unless it holds a link of the document's (one whose text is only white space): then the text goes in beside the link by span insertion, and the link's address is never read back from the page (`holdsDocumentLink`). In the rewrite a pasted link is written only to a web or mail address; the paste step adds the others. The markdown subset reads a link's address to the `)` that closes it, past any pair of brackets inside it but not past the subset's markup (an escaped character, a link's `[`, emphasis, a line break) once it has passed one; the rewrite escapes brackets in text outside a link, so a `)` typed after a link to an address with an unpaired `(` stays text (#1933). |

### Re-render & focus behavior

`commitBlock` re-renders the committed block from the live session for canonical HTML. A
list item is re-rendered only while tracked changes are shown, where the commit's insertions
and deletions appear only once it is (#1916), on blur as when a merge-built link's code markers
settle and commit at once (`keepsListItemAsShown`, #1933); with them hidden the page already shows what was
typed. The single-block render numbers a list item from the whole document's numbering (in a
package with a styles part, which Word always writes; without one it numbers the item alone, as
every single-block render does), and re-rendering during the blur leaves the browser's focus
transfer to the clicked block alone.
Only the underlying session op changes. Because
`ReplaceTextAtSpan` returns the same anchor (no unid churn), `syncBlock` keeps the id
stable across the flush-before-structural-op path.

### Error handling

If `ReplaceTextAtSpan` returns a non-success result, revert the DOM to `committedText`
(identical to today's `ReplaceText`-failure path), keeping the view in sync with truth.

### Disposition of `serializeInlineMarkdown`

Left exported (removing an export would break npm consumers) but no longer on the commit
path. M1's "preserve bold/italic/link on edit" behavior is subsumed and strictly improved:
all run formatting now survives structurally, not just the markdown-expressible subset.

## Ripple

`editor.ts` only:

1. Add `ReplaceTextAtSpan: (handle, anchor, spanStart, spanLength, replace) => string` to
   the `DocxEditorExports.DocxSessionBridge` interface (it is already present on the real
   bridge and on `DocxodusWasmExports`).
2. Rewrite `commitBlock` and `syncBlock` per the algorithm above; standardize the
   `committedText` baseline to content text.

## Testing

New `editor.spec.ts` cases against a rich-formatted fixture (`HC031-Complicated-Document.docx`
carries bold / colored / sized runs):

1. **Untouched-run fidelity:** type into the middle of a formatted run, blur, `save()`,
   reopen → the untouched runs' formatting survives the round-trip.
2. **Boundary inheritance:** type at a run boundary → the new text carries the expected
   neighbor formatting.
3. **Cross-run delete:** delete a selection spanning two differently-formatted runs →
   the surviving text keeps its formatting.

`ReplaceTextAtSpan`'s rPr-preservation contract already has .NET coverage; no new .NET
tests are required, though one may be added if a gap surfaces.

## Risks

- **Offset divergence:** if `blockContentText` ever diverges from the session's flat
  run-text for some character, the diff span maps to the wrong runs → visible corruption.
  Mitigated by the by-construction invariant (`committedText` is derived from
  session-rendered HTML), the DOM-revert safety net on failure, and the new round-trip
  tests. This is the same invariant the existing split/merge already trust.
- **Non-contiguous multi-region edits in one blur** widen the replaced span (Approach C
  territory). Correct, but loses formatting on any untouched runs *between* the scattered
  edits. Real block-edit commits are contiguous; deferred unless it bites.

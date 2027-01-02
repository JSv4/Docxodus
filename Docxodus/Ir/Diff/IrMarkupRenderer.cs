#nullable enable

using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus.Ir;
using Docxodus.Internal;
using static Docxodus.Ir.Diff.IrPreservedSources;
using static Docxodus.Ir.Diff.IrTokenText;

namespace Docxodus.Ir.Diff;

/// <summary>
/// Renders an <see cref="IrEditScript"/> into a NATIVE OOXML tracked-revisions document (M2.4 Task 3 —
/// the core <c>w:ins</c>/<c>w:del</c> renderer). The output obeys the <c>WmlComparer</c> contract:
/// <b>accept-all-revisions yields the RIGHT document's content; reject-all yields the LEFT's</b>, proven
/// against <see cref="RevisionProcessor"/> as the round-trip oracle.
/// </summary>
/// <remarks>
/// <para><b>Signature rationale.</b> <see cref="Render"/> takes the original <see cref="WmlDocument"/>s
/// (not the already-built <see cref="IrDocument"/>s) for two reasons. (1) <b>Package base.</b> The output
/// is assembled on the LEFT document's package so styles, numbering, fonts, settings, theme, and left-side
/// media parts carry over by reuse — exactly what WmlComparer does
/// (<c>WmlComparer.ProduceDocumentWithTrackedRevisions</c> opens a clone of source1/LEFT and swaps only the
/// body, then copies the right document's missing styles/numbering). We need the live LEFT package, not
/// just its IR. (2) <b>Provenance.</b> Building runs from provenance-cloned source XML preserves ALL run
/// properties — including the UNMODELED rPr the <see cref="IrRunFormat"/> model does not capture. The
/// adapter/scoreboard reads its IRs with <c>RetainSources=false</c> (no per-node <c>Source.Element</c>), so
/// the renderer needs snapshots read with <c>RetainSources=true</c> + <c>RevisionView=Accept</c> to obtain the
/// accept-clean source <c>w:p</c>/<c>w:tbl</c> elements it clones from. (Reading with Accept matches the IR the
/// script was built over — the adapter reads Accept too — so anchors resolve identically.) It reads them
/// itself unless the caller supplies them: <see cref="DocxDiffComparison"/> already holds provenance-bearing
/// snapshots of the same inputs and hands them over, which is why <see cref="Render"/> takes the optional
/// <c>sourceIrLeft</c>/<c>sourceIrRight</c> pair.</para>
///
/// <para><b>Why clone from provenance, split at token boundaries.</b> For a Modified paragraph we must wrap
/// only the changed runs in <c>w:ins</c>/<c>w:del</c> while leaving Equal runs untouched. The token diff
/// carries half-open CHAR spans (the tokenizer's coordinate space — counting only emitted <c>w:t</c> text,
/// with tab/break/note-ref/image/opaque/textbox each 0 wide). We walk the source paragraph's run-level
/// children mirroring the tokenizer's char advance EXACTLY, and split a run whose <c>w:t</c> text straddles a
/// span boundary — cloning the run and trimming its text — so the run's <c>w:rPr</c> (modeled AND unmodeled)
/// rides along on each fragment. This is strictly more faithful than rebuilding runs from <see cref="IrRunFormat"/>.</para>
///
/// <para><b>Revision ids.</b> A single ascending counter per <see cref="Render"/> call, starting at 1 — NO
/// static state. (The s_MaxId lesson: WmlComparer's process-global <c>s_MaxId</c> static is reset at the top
/// of every run precisely because a shared mutable static collides across concurrent/re-entrant comparisons;
/// a per-call counter sidesteps that hazard entirely.) Every <c>w:ins</c>/<c>w:del</c> — run-level and the
/// paragraph-mark markers in <c>w:pPr/w:rPr</c> — gets a unique id; author/date come from
/// <see cref="IrDiffSettings.AuthorForRevisions"/>/<see cref="IrDiffSettings.DateTimeForRevisions"/>
/// (deterministic epoch by default). The counter is an instance field on a per-call <see cref="RenderState"/>,
/// so two concurrent renders never share it.</para>
///
/// <para><b>Scope (Task 3).</b> Body paragraphs only — table/move/format/note markup is Task 4. To keep THE
/// INVARIANT holding now, every construct this task does not yet render finely falls back to a CONSERVATIVE
/// whole-block insert/delete that still round-trips:
/// <list type="bullet">
/// <item><see cref="IrEditOpKind.EqualBlock"/> → the RIGHT block's content verbatim (we pick right, not left:
/// the two are content-equal, and the right side carries the trailing-format/rsid state of the ACCEPTED
/// document, so an accept-all output matches right byte-for-runs without a re-coalesce).</item>
/// <item><see cref="IrEditOpKind.InsertBlock"/> → the right block, every run wrapped in <c>w:ins</c>, the
/// paragraph mark marked inserted (<c>w:ins</c> in <c>w:pPr/w:rPr</c>).</item>
/// <item><see cref="IrEditOpKind.DeleteBlock"/> → the left block, runs wrapped in <c>w:del</c> (<c>w:t</c>→
/// <c>w:delText</c>), the paragraph mark marked deleted (<c>w:del</c> in <c>w:pPr/w:rPr</c>).</item>
/// <item><see cref="IrEditOpKind.ModifyBlock"/> with a paragraph token diff → per-span run wrapping (the fine
/// path). Equal/FormatChanged spans → right-side runs as-is; Insert spans → <c>w:ins</c>; Delete spans →
/// <c>w:del</c>/<c>delText</c>.</item>
/// <item><see cref="IrEditOpKind.FormatOnlyBlock"/> → the right block with each run stamped a
/// <c>w:rPrChange</c> carrying the LEFT run's old <c>w:rPr</c> (Task 4): accept keeps the right formatting,
/// reject restores the left.</item>
/// <item>A TABLE ModifyBlock, a non-paragraph Modified pair, moves, and notes → a conservative whole-block
/// <c>w:del</c> of the LEFT block immediately followed by a <c>w:ins</c> of the RIGHT block. Accept keeps the
/// right (correct), reject keeps the left (correct); the text-level invariant holds. Task 4 replaces these
/// with native table/move/note markup.</item>
/// </list></para>
///
/// <para><b>FormatChanged-span markup (Task 4).</b> A <see cref="IrTokenOpKind.FormatChanged"/> span is
/// TEXT-equal on both sides but FORMAT-differing. It renders as the RIGHT-side runs (accepted-state
/// formatting), each stamped a <c>w:rPrChange</c> whose inner <c>w:rPr</c> is the LEFT run's old formatting
/// (recovered positionally from the left source run at the aligned char). Accept drops the rPrChange (keeps
/// the right format); reject swaps the run's rPr to the rPrChange's inner rPr (restores the left format). The
/// strengthened invariant compares the boundary-normalized modeled-only block format signature on BOTH sides,
/// so format round-trips, not just text.</para>
///
/// <para><b>Note scopes (Task 4).</b> <see cref="IrEditScript.NoteOps"/> are NOT rendered into footnote/
/// endnote part markup yet. The body still round-trips; note-scope markup + id uniqueness across scopes is
/// Task 4.</para>
/// </remarks>
internal static partial class IrMarkupRenderer
{
    /// <summary>TRANSIENT marker attribute carrying a source <c>w:hyperlink</c>'s document-order ordinal onto
    /// each emitted wrapper clone, so <see cref="CoalesceAdjacentHyperlinks"/> can rejoin ONLY the fragments of
    /// the SAME source link. In the <c>pt:</c> namespace so the body's blanket <c>pt:</c> strip would catch any
    /// stray, but the coalescer removes it explicitly before output regardless.</summary>
    private static readonly XName SourceLinkId = PtOpenXml.pt + "SourceLinkId";

    /// <summary>TRANSIENT marker attribute carrying a source <c>w:hyperlink</c>'s RESOLVED target (external URI,
    /// or <c>"#" + anchor</c> for an internal link) onto each emitted wrapper clone. It lets
    /// <see cref="CoalesceAdjacentHyperlinks"/> merge a fully-replaced single link's pure <c>w:del</c>+<c>w:ins</c>
    /// fragments (same target on both sides — #232) while keeping the WC019 whole-anchor RETARGET separate (the
    /// del/ins fragments carry the SAME <c>r:id</c> STRING at coalesce time but DIFFERENT resolved targets, so a
    /// string compare cannot tell them apart — the resolved URI can). Del fragments come from the LEFT model and
    /// carry the LEFT target; ins/plain fragments come from the RIGHT model and carry the RIGHT target; a run
    /// merges only when every fragment's target agrees. In the <c>pt:</c> namespace (blanket-stripped), and
    /// removed explicitly before output regardless.</summary>
    private static readonly XName SourceLinkTarget = PtOpenXml.pt + "SourceLinkTarget";

    /// <summary>Identifies a style definition independently of the source <see cref="XElement"/>.
    /// Style ids are typed in OOXML, so the type participates in right-import provenance.</summary>
    private readonly record struct StyleIdentity(string Type, string Id);

    /// <summary>
    /// A deliberately scoped, reversible package-presentation plan. OOXML has no native tracked revision for
    /// <c>docDefaults</c>, theme, numbering, or settings parts, so the output keeps the left package parts and
    /// materializes only a proven docDefaults-only delta into the CURRENT payload of shared style definitions.
    /// The old effective payload is carried by the standard style-level pPrChange/rPrChange markers, making
    /// accept/reject switch presentation without a hidden package swap.
    /// </summary>
    private sealed record DocDefaultsStyleProjection(HashSet<StyleIdentity> Styles)
    {
        public bool Includes(string? type, string? id) =>
            type is not null && id is not null && Styles.Contains(new StyleIdentity(type, id));
    }

    // Mirrors the tail of DocxSession.PPrChildOrder after w:spacing. When a right-only style
    // delegates paragraph spacing to defaults, the materialized w:spacing must precede the first
    // present CT_PPrBase child in this set (for example w:ind or w:jc), not merely w:outlineLvl.
    private static readonly HashSet<XName> PPrChildrenAfterSpacing = new()
    {
        W.ind,
        W.contextualSpacing,
        W.mirrorIndents,
        W.suppressOverlap,
        W.jc,
        W.textDirection,
        W.textAlignment,
        W.textboxTightWrap,
        W.outlineLvl,
        W.divId,
        W.cnfStyle,
        W.rPr,
        W.sectPr,
        W.pPrChange,
    };

    // Mirrors the tail of PtOpenXmlUtil.Order_rPr after w:kern. Synthesized kerning must remain
    // between w:w and w:position even when a copied style has no explicit size; appending it after
    // w:lang, for example, produces schema-invalid CT_RPr ordering.
    private static readonly HashSet<XName> RPrChildrenAfterKern = new()
    {
        W.position,
        W.sz,
        W14.wShadow,
        W14.wTextOutline,
        W14.wTextFill,
        W14.wScene3d,
        W14.wProps3d,
        W.szCs,
        W.highlight,
        W.u,
        W.effect,
        W.bdr,
        W.shd,
        W.fitText,
        W.vertAlign,
        W.rtl,
        W.cs,
        W.em,
        W.lang,
        W.eastAsianLayout,
        W.specVanish,
        W.oMath,
    };

    // Schema order for the properties produced by the reversible docDefaults projection. Effective formatting
    // is assembled from several cascade layers, so a later override can otherwise be appended after an earlier
    // property with a higher schema position (for example an inherited w:rFonts after w:b). Keep unknown/
    // extension children stable at the tail; the v1 projection admits only literal WordprocessingML properties.
    private static readonly string[] StylePPrChildOrder =
    {
        "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
        "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
        "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
        "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
        "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
        "sectPr", "pPrChange",
    };

    private static readonly string[] StyleRPrChildOrder =
    {
        "moveFrom", "moveTo", "ins", "del", "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps",
        "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof",
        "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz",
        "wShadow", "wTextOutline", "wTextFill", "wScene3d", "wProps3d", "szCs", "highlight", "u",
        "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
        "specVanish", "oMath", "rPrChange",
    };

    /// <summary>
    /// Render <paramref name="script"/> into a tracked-revisions <see cref="WmlDocument"/> on the LEFT
    /// document's package. <paramref name="left"/>/<paramref name="right"/> are the original documents the
    /// script was built over; <paramref name="settings"/> supplies author/date/granularity. The returned
    /// document satisfies: <c>AcceptRevisions(result)</c> content-equals <paramref name="right"/> and
    /// <c>RejectRevisions(result)</c> content-equals <paramref name="left"/> at the per-block text level.
    /// </summary>
    public static WmlDocument Render(
        IrEditScript script, WmlDocument left, WmlDocument right, IrDiffSettings settings,
        IrDocument? sourceIrLeft = null, IrDocument? sourceIrRight = null, IrPreservedSources? preserved = null)
    {
        ArgumentNullException.ThrowIfNull(script);
        ArgumentNullException.ThrowIfNull(left);
        ArgumentNullException.ThrowIfNull(right);
        ArgumentNullException.ThrowIfNull(settings);

        // Both documents are needed WITH provenance so we can clone source w:p/w:tbl elements. RevisionView
        // is Accept to match the IR the script was built over (the adapter reads Accept), so every block
        // anchor in the script resolves to a block in these snapshots' AnchorIndex.
        //
        // A caller that already holds such a snapshot of these exact documents passes it in and the read is
        // skipped: on a heavyweight document the two reads cost more than everything else this method does
        // put together, and DocxDiffComparison holds provenance-bearing snapshots of precisely these inputs.
        // Provenance is equality-neutral (see IrProvenance), so a RetainSources snapshot is node-for-node
        // value-equal to the retention-off one the script was built over — passing it in cannot change what
        // is rendered. When either side is absent both are re-read, so a partial hand-off is never mixed
        // with a fresh read of the other side.
        IrDocument irLeft, irRight;
        if (sourceIrLeft is not null && sourceIrRight is not null)
        {
            irLeft = sourceIrLeft;
            irRight = sourceIrRight;
        }
        else
        {
            var readOpts = new IrReaderOptions
            {
                RetainSources = true,
                RevisionView = RevisionView.Accept,
                UnidAssignment = UnidAssignment.IdentityBearing,
            };
            irLeft = IrReader.Read(left, readOpts);
            irRight = IrReader.Read(right, readOpts);
        }

        var state = new RenderState(irLeft, irRight, settings)
        {
            CommentAttachments = script.CommentAttachments ?? IrCommentAttachments.Plan(irLeft, irRight, script.Operations),
        };
        state.RightSource = ProjectConsumerDocDefaults(left, right, state);
        state.RightSource = ProjectTableStyleMargins(left, right, state);
        state.ChangedDefaultParagraphStyleId = ReadChangedDefaultParagraphStyleId(left, right, state);

        if (settings.PreserveInputRevisions)
        {
            preserved ??= IrPreservedSources.Read(irLeft, irRight, left, right);
            state.PreservedOriginals = preserved.RightOriginals;
            state.SharedRightPreservedOriginals = preserved.SharedRightOriginals;
            state.LeftPreservedOriginals = preserved.LeftOriginals;
            state.LeftDeletedInsertionOriginals = preserved.LeftDeletedInsertions;
            state.SharedRemovals = preserved.SharedRemovals;
            AcceptHalfDrawnMoves(script, state);
            state.PreservedReplacements = preserved.ReplacementAnchors;
            state.SeedGeneratedIdsAbovePreservedOriginals();
        }

        // Assemble the new body's block-level children (w:p / w:tbl), in script order with Word's
        // replace-gap arrangement (inserted blocks before deleted ones inside each gap).
        var bodyBlocks = new List<XElement>();
        RenderBlockOpsWordShaped(script.Operations, state, bodyBlocks);
        if (state.LeftPreservedOriginals is not null)
            PairMoveRanges(bodyBlocks);
        LowerUnpairedMoveRanges(bodyBlocks, state.GeneratedMoveNames);

        // SimplifyMoveMarkup (Task 4): rewrite native move markup as del/ins + strip range markers, a
        // post-pass mirroring WmlComparer.SimplifyMoveMarkupToDelIns (a Word-compat workaround). Operates on
        // the assembled blocks in place before they enter the package.
        if (settings is { RenderMoves: true, SimplifyMoveMarkup: true })
            SimplifyMoveMarkup(bodyBlocks);

        // Reproduce Word's compare-output normalization of fixed-width tables (materialize the hairline
        // cell-margin/table-indent inset Word backfills), so rendered tables land where Word's do instead
        // of shifting under the renderer's own default cell margin. See WordCompareTableNormalizer.
        WordCompareTableNormalizer.NormalizeAll(bodyBlocks);

        // Drop the assembled blocks into a clone of the LEFT package, preserving its trailing top-level
        // w:sectPr (last-section metadata). Copy the RIGHT document's missing styles/numbering for continuity
        // (mirrors WmlComparer: right-only styles/legal numbering must survive in the merged output).
        var result = new WmlDocument(left);
        using (var streamDoc = new OpenXmlMemoryStreamDocument(result))
        {
            using (var wDoc = streamDoc.GetMeasuredWordprocessingDocument())
            using (var rightStream = new OpenXmlMemoryStreamDocument(right))
            using (var wDocRight = rightStream.GetMeasuredWordprocessingDocument())
            {
                var main = wDoc.MainDocumentPart
                    ?? throw new DocxodusException("LEFT document has no MainDocumentPart.");
                var mainXDoc = main.GetXDocument();
                var bodyEl = mainXDoc.Root?.Element(W.body)
                    ?? throw new DocxodusException("LEFT document has no w:body.");

                // Capture this predicate while MAIN still is the untouched LEFT package.  Once
                // the body is assembled below, the output deliberately contains clones from both
                // sides and can no longer serve as evidence that a font list was shared by the
                // original inputs.
                var sharedCssFontStacks = DirectCssFontStacks(main);
                if (wDocRight.MainDocumentPart is { } rightMainForFontStacks)
                    sharedCssFontStacks.IntersectWith(DirectCssFontStacks(rightMainForFontStacks));
                else
                    sharedCssFontStacks.Clear();

                // A very narrow malformed-input compatibility shape: a complete body replacement can
                // introduce an entirely new paragraph-style universe into a left package that has no
                // defaults or default paragraph style of its own. Word projects the USED inserted styles
                // against the left package's stock defaults (rather than raw-copying them), which keeps
                // their line metrics compact. The helper proves all of the safety preconditions while the
                // package still contains the original LEFT stories; outside that shape it returns null and
                // style treatment remains the established general path.
                var leftHadTheme = main.ThemePart is not null;
                // Word's compatibilityMode rule keys on whether the ORIGINAL shipped a settings part at
                // all (none → Word 2007 mode 12); a settings stub is backfilled into the output below,
                // so capture the original's shape now. See WordCompareSettingsBackfill.
                var leftHadSettingsPart = main.DocumentSettingsPart is not null;
                // A left package with NO styles part at all takes the RIGHT's style definitions
                // wholesale — Word's compare output for this shape carries every right style
                // definition unchanged (a used ListParagraph's contextualSpacing is what keeps
                // inserted bullet lists tight) while its docDefaults remain the STOCK backfill
                // below, never the right's (both decoded from oracle outputs of style-less
                // originals). With no left definitions there is nothing to collide with or
                // preserve, so the wholesale copy is the safest of the style-provenance shapes.
                AdoptRightStyleDefinitionsForStylelessLeft(main, wDocRight.MainDocumentPart);
                var insertedStyleNormalization = TryCreateInsertedStyleNormalization(
                    script, state, main, wDocRight.MainDocumentPart);
                var docDefaultsStyleProjection = TryCreateDocDefaultsStyleProjection(wDoc, wDocRight, state);

                // Preserve the trailing top-level sectPr (a direct child of w:body that is NOT inside a pPr).
                var trailingSectPr = bodyEl.Elements(W.sectPr).LastOrDefault();

                // Trailing-section property tracking (block-format-change family, Phase 3): when the left/right
                // trailing sectPr differ in their PROPERTIES (page size/margins/columns/…, ignoring header/footer
                // references + rsids), stamp native w:sectPrChange — the right properties are applied and the left
                // properties preserved in the marker. References (owned by the header/footer machinery, which runs
                // later and mutates them) and any mid-document sectPr inside a pPr are untouched (v1 ceilings).
                // A side MISSING its trailing sectPr entirely reads as the DEFAULT section (Word's rule): a
                // right-only sectPr is adopted (its page setup renders) over an archived default section, and a
                // left-only sectPr is replaced by the default section with the left's properties archived.
                if (settings.TrackSectionFormatChanges)
                {
                    var rightTrailingSectPr = wDocRight.MainDocumentPart?.GetXDocument().Root?
                        .Element(W.body)?.Elements(W.sectPr).LastOrDefault();
                    if (trailingSectPr != null && rightTrailingSectPr != null)
                    {
                        if (SectPrPropsDiffer(trailingSectPr, rightTrailingSectPr))
                            ApplySectPrChange(trailingSectPr, trailingSectPr, rightTrailingSectPr, state);
                    }
                    else if (trailingSectPr == null && rightTrailingSectPr != null)
                    {
                        // Adopt the right's PROPERTIES only: header/footer references carry right-package
                        // r:ids and belong to the header/footer machinery, which wires the output's own.
                        // The absent left reads as the default section, so the differ test folds defaults
                        // into both sides (a right that merely spells the defaults out is no change).
                        trailingSectPr = new XElement(W.sectPr,
                            rightTrailingSectPr.Elements().Where(IsSectPrProp)
                                .Select(e => StripUnids(new XElement(e))));
                        if (SectPrPropsDiffer(DefaultSectPrLive(), EffectiveSectPrProps(rightTrailingSectPr)))
                            ApplySectPrChange(trailingSectPr, DefaultSectPrArchive(), rightTrailingSectPr, state);
                    }
                    else if (trailingSectPr != null && rightTrailingSectPr == null)
                    {
                        if (SectPrPropsDiffer(EffectiveSectPrProps(trailingSectPr), DefaultSectPrLive()))
                            ApplySectPrChange(trailingSectPr, trailingSectPr, DefaultSectPrLive(), state);
                    }
                }

                bodyEl.Elements().Where(e => e.Name != W.sectPr).Remove();
                // Re-add the rendered blocks BEFORE the trailing sectPr (schema: sectPr is last in body).
                if (trailingSectPr != null)
                {
                    if (trailingSectPr.Parent != null)
                        trailingSectPr.Remove();
                    bodyEl.Add(bodyBlocks);
                    bodyEl.Add(trailingSectPr);
                }
                else
                {
                    bodyEl.Add(bodyBlocks);
                }

                // Import media referenced by RIGHT-side cloned content (image embeds on inserted/equal runs)
                // into the LEFT-based package, rewriting the cloned elements' relationship ids IN PLACE — done
                // BEFORE PutXDocument so the in-tree XElements are the live ones MoveRelatedPartsToDestination
                // mutates. Uses the same proven part-copy/fresh-rId path WmlComparer uses for inserted drawings.
                var rightMain = wDocRight.MainDocumentPart;
                ImportRightSourcedMedia(state.RightSourcedClones, main, rightMain, streamDoc, rightStream);

                // Strip ALL engine-internal pt:Unid bookkeeping attributes from the assembled body (cloned runs
                // inside ins/del wrappers carry them too; a single sweep here catches every nested occurrence).
                foreach (var attr in bodyEl.DescendantsAndSelf().Attributes()
                             .Where(a => a.Name.Namespace == PtOpenXml.pt).ToList())
                    attr.Remove();

                main.PutXDocument();

                // Note-scope markup (Task 4): apply each note's edit ops INSIDE the footnotes/endnotes parts.
                // The output package carries the LEFT notes; we rebuild each diffed note's block content from its
                // ops (same dispatch as the body — anchors resolve in the shared AnchorIndex) so accept/reject
                // round-trips note content too. Done BEFORE PutXDocument of the note parts.
                if (script.NoteOps is { Count: > 0 })
                    RenderNoteScopes(script.NoteOps, state, main, wDocRight, settings, streamDoc, rightStream);
                ReconcileUnchangedNoteMarkers(main, wDocRight.MainDocumentPart, script.NoteOps, state);

                // Header/footer story markup (2026-07-03 campaign): apply each changed story's edit ops
                // INSIDE its header/footer part (the output package carries the LEFT parts; a changed
                // story is rebuilt from its ops with native w:ins/w:del markup, so accept/reject
                // round-trips header/footer content too). Unchanged stories keep the verbatim carry-over.
                if (script.HeaderFooterOps is { Count: > 0 })
                    RenderHeaderFooterScopes(script.HeaderFooterOps, state, main,
                        wDocRight.MainDocumentPart, settings, streamDoc, rightStream);

                // Story-reference reconciliation — MUST run after the story machinery above so its
                // part mapping is known. Cloned RIGHT-side content (a paired paragraph's adopted pPr,
                // a seam, a whole-block insert) can carry inline w:sectPr story references under the
                // RIGHT package's r:ids, which in this left-based package are dangling or name a
                // relationship of the wrong kind — LibreOffice refuses such a package outright.
                // Each reference is REBOUND to the output part carrying that story (the left part the
                // story diff merged into for a matched pair, the freshly-inserted part for a
                // right-only story, or a wholesale import as a last resort); only references no
                // package can resolve are dropped (absent reference ⇒ OOXML section inheritance).
                RebindOrStripStoryReferences(state, main, wDocRight.MainDocumentPart);

                // Note-id renumber pass (M2.6 Task 1): mirror the oracle's ChangeFootnoteEndnoteReferencesToUniqueRange.
                // Walk the produced body in document order; every footnote/endnote reference gets a sequential id
                // (body-reference order, base 1), each note DEFINITION is renumbered + reordered to match, and the
                // reserved separator/continuation boilerplate notes keep their ids. Runs for EVERY render (cheap and
                // idempotent when ids already coincide) so accept-by-right-order / reject-by-left-order both hold.
                var footnoteRemap = RenumberNoteIds(main, W.footnoteReference, W.footnote, W.footnotes,
                    main.FootnotesPart, wDocRight.MainDocumentPart?.FootnotesPart,
                    ReIdMatchedNotes(script.NoteOps, IrNoteKind.Footnote));
                var endnoteRemap = RenumberNoteIds(main, W.endnoteReference, W.endnote, W.endnotes,
                    main.EndnotesPart, wDocRight.MainDocumentPart?.EndnotesPart,
                    ReIdMatchedNotes(script.NoteOps, IrNoteKind.Endnote));
                RemapNestedNoteReferences(main, footnoteRemap, endnoteRemap);

                // Comment fidelity passes (the comment analogue of NormalizeBookmarks). A commented paragraph now
                // renders FINELY (token-granular), carrying its range markers + reference run through the diff.
                // First merge any RIGHT-only comment definitions (+ commentsExtended/commentsIds threading) the
                // emitted right-sourced content references, so the LEFT-based comments part resolves every
                // reference. Then reconcile the body's markers to unique ids, 1:1 range pairing, and exactly-one
                // resolved definition per reference — collapsing an unchanged comment to a single bare range
                // (survives accept AND reject) and renumber-deduping a rewritten comment's del/ins copies.
                // Header and footer stories the story diff rebuilt carry comment markers too, through the same
                // passes, against the comments anchored in each document's headers and footers (issue #1174).
                var storyParts = state.RenderedStoryParts.Distinct().ToList();
                MergeRightCommentDefinitions(main, wDocRight.MainDocumentPart, streamDoc, rightStream,
                    storyParts.Select(p => p.GetXDocument().Root).OfType<XElement>());
                NormalizeComments(main, BodyCommentIds(state.Left), BodyCommentIds(state.RightSource), state);
                if (storyParts.Count > 0)
                {
                    var (leftStoryIds, rightStoryIds) = (StoryCommentIds(state.Left), StoryCommentIds(state.RightSource));
                    foreach (var storyPart in storyParts)
                        NormalizeComments(main, storyPart, storyPart.GetXDocument().Root, leftStoryIds, rightStoryIds, state);
                }
                // The output's comments part is cloned from the LEFT/original, so a LEFT comment whose
                // annotated content the diff fully replaced — leaving no marker anywhere — leaves its
                // w:comment definition dangling. Word's compare output never emits such an orphan; prune them
                // (and their threading metadata). See PruneOrphanedComments.
                PruneOrphanedComments(main);
                CompleteCommentThreadingEntries(main);

                // Bookmark normalization pass: an edit straddling a bookmark range endpoint, or a dense
                // overlapping content-region layout, can leave the rendered body with a duplicate bookmark id
                // (schema-invalid Sem_UniqueAttributeValue), an unpaired marker, or a COMMON bookmark surviving
                // only one of accept/reject. Reconcile, identity-aware: a bookmark present in BOTH sources is
                // collapsed to a single BARE pair (survives accept AND reject); a genuinely inserted/deleted one
                // keeps its w:ins/w:del context; ids are made unique and every start↔end re-paired — so reject ≡
                // left / accept ≡ right at the bookmark-structure level and every REF/PAGEREF/NOTEREF/HYPERLINK\l
                // + internal hyperlink anchor still resolves.
                NormalizeBookmarks(main, state);

                // Field-context normalization: field plumbing (w:fldChar/w:instrText) is kept across edit
                // boundaries (AlwaysKeep) so a REF/PAGEREF field is never orphaned, but a boundary may leave the
                // plumbing in the wrong revision wrapper (e.g. a begin/separate run wrapped in w:ins after the
                // text before the field was edited — the field would then vanish on reject). Re-home each field's
                // plumbing to the field's own context in every rendered story (body, headers/footers, and notes):
                // bare for an unchanged or result-edited field (survives accept AND reject), left in w:del/w:ins
                // for a wholly deleted/inserted field.
                NormalizeFields(main);

                // Style-definition provenance (decoded from Word's compare output): the result
                // keeps the LEFT document's styles part — docDefaults/theme/latentStyles byte-identical
                // to the left — while each style whose RAW definition formatting differs between the
                // sides has its CURRENT payload updated to the RIGHT document's EFFECTIVE formatting,
                // with the left's effective payload archived in a tracked rPrChange/pPrChange INSIDE
                // the style definition. Eligible raw-equal styles also receive a reversible projection
                // when a literal docDefaults delta is the only safe presentation difference. Right-only
                // styles are copied in. Numbering keeps the existing missing-copy treatment (numId
                // collisions are remapped there, not overwritten).
                var styleIdRemap = new StyleIdRemap();
                var rightImportedStyles = TrackStyleDefinitionChanges(
                    wDoc, wDocRight, state, insertedStyleNormalization, leftHadTheme, docDefaultsStyleProjection,
                    styleIdRemap);
                // Equal blocks and archived pPr values are cloned verbatim, so neither path passes
                // through the paired-paragraph style guard. Once the final styles part is known,
                // discard only paragraph-style references which cannot resolve there.
                DropDanglingParagraphStyleRefs(main);
                // The output's surviving body is RIGHT-sourced (equal/inserted/modified blocks emit
                // the right document's XML) while the numbering part is seeded from the LEFT. When
                // a numId collides across the sides with different content, the copy renumbers the
                // right's definition to a fresh id — rebind every surviving reference to it, or
                // right-sourced lists silently resolve against the left's definition (decimal
                // rendering as the left's bullets). Deleted (left-sourced) paragraphs — the ones
                // whose paragraph mark carries w:del — keep the left id untouched, as do archived
                // left properties inside *Change elements.
                // The copy runs under the alignment-aware Word-parity rule: a right list instance
                // reuses a LEFT definition ONLY when the diff aligned a surviving paragraph pair
                // carrying both numIds (the counter must continue across an inserted item joining
                // a surviving list); every other USED imported instance gets its own fresh cloned
                // abstractNum, like Word's compare output — content-based dedup onto a left
                // abstractNum would make LibreOffice (which keys list counters by abstractNumId)
                // CONTINUE numbering across two genuinely different lists where Word RESTARTS.
                // Definitions nothing in the output references keep the legacy dedup treatment.
                var numberingBeforeCopy = StyleIdRemap.ChildrenSnapshot(main.NumberingDefinitionsPart);
                var numIdMap = PackageMerge.CopyMissingNumberingFromOneDocToAnother(
                    wDocRight, wDoc, rightStream.GetPackage(), streamDoc.GetPackage(),
                    CollectAlignedNumIdPairs(script, state),
                    CollectRightNumberingUsage(wDocRight.MainDocumentPart, rightImportedStyles),
                    source: irRight, destination: irLeft);
                RebindRightNumberingReferences(main, numIdMap, state);
                RebindRightImportedStyleNumberingReferences(
                    main.StyleDefinitionsPart, rightImportedStyles, numIdMap);
                // Right numbering levels copied in may name a right style imported under a fresh id.
                styleIdRemap.ApplyToChildrenAddedSince(main.NumberingDefinitionsPart, numberingBeforeCopy);
                // Word-parity repair: a body numPr referencing a numId with NO definition (tool-made
                // corpus inputs ship this) renders as a plain paragraph in LibreOffice, while Word
                // synthesizes a decimal multilevel definition on open — its compare oracle carries
                // exactly that. Mirror the repair so numbered lists survive into the redline.
                RepairDanglingNumberingReferences(main);
                KeepStoriesLastMarks(main, state);
                // Word always writes a settings part; a package without one makes LibreOffice fall
                // back to its own default tab stop (≈709 twips) instead of Word's 720, drifting every
                // tab-positioned run cumulatively. Backfill a minimal settings part with the 720-twip
                // default so tab metrics match the oracle (tool-generated corpus inputs ship without).
                if (main.DocumentSettingsPart is null)
                {
                    var settingsPart = main.AddDeterministicPart<DocumentSettingsPart>("rIdSettingsBackfill");
                    settingsPart.GetXDocument().Add(new XElement(W.settings,
                        new XAttribute(XNamespace.Xmlns + "w", W.w.NamespaceName),
                        new XElement(W.defaultTabStop, new XAttribute(W.val, 720))));
                    settingsPart.PutXDocument();
                }
                // settings.xml canonical-children backfill (same provenance rule as theme/docDefaults/
                // fontTable): Word's compare output synthesizes compat/compatibilityMode + a small set of
                // canonical settings for every document even when the source carries an empty stub. Only
                // compatibilityMode is rendering-relevant — it selects LibreOffice's layout-engine emulation,
                // so an output missing it lays out under a different engine than Word's redline (which always
                // carries one) and a rendered redline diverges from Word's compare output. See WordCompareSettingsBackfill.
                WordCompareSettingsBackfill.Backfill(main, wDocRight.MainDocumentPart, leftHadSettingsPart);
                // Theme backfill: without a theme part, LibreOffice resolves scheme colors
                // (bg1/tx1/accentN) to BLACK — right-sourced charts and shapes render as black
                // boxes. Word's compare output always carries a theme, and when the ORIGINAL (left)
                // document has none Word supplies its STOCK default — NOT the revised document's
                // theme (adopting the right's shifts every theme-referencing cloned run's font away
                // from the oracle). Backfill Word's stock theme byte-for-byte (WordStockTheme:
                // Aptos fonts, 2023+ palette — verified identical across 164 Word outputs).
                if (!leftHadTheme)
                    BackfillDefaultTheme(main);
                // docDefaults backfill (same provenance rule as the theme): when the left's styles
                // part carries no w:docDefaults, Word's compare output backfills Word's STOCK
                // docDefaults — never the revised document's. Which stock depends on whether the
                // left had a theme: themeless lefts are seeded like a new document (modern stock:
                // sz 24, spacing after=160 line=278, kern, ligatures — the era of the stock theme
                // above), while a left with its own theme gets the classic-era stock (sz 22,
                // line=259). Verified across the six corpus oracles whose lefts lack docDefaults
                // (two byte-identical groups keyed exactly on theme presence).
                BackfillStockDocDefaults(main, leftHadTheme);

                // fontTable/webSettings backfill (same provenance rule as theme/docDefaults): Word's
                // compare output SYNTHESIZES word/fontTable.xml + word/webSettings.xml for every document
                // even when the inputs carry neither. The fontTable's per-font panose/family metrics steer
                // LibreOffice's substitution of absent fonts (Aptos/Calibri/CSS stacks); without it our
                // output substitutes those fonts DIFFERENTLY from Word's redline (which always carries one),
                // so a rendered redline diverges from Word's compare output even on a byte-identical body.
                // See WordCompareFontTableBackfill.
                WordCompareFontTableBackfill.Backfill(main, wDocRight.MainDocumentPart);

                // Some HTML-to-DOCX producers write CSS font-family lists directly into w:rFonts
                // (for example "Roboto, sans-serif").  Word's comparison output keeps that raw
                // string, but LibreOffice does not apply Word's fallback behavior when rendering a
                // tracked document.  A tightly-scoped compatibility projection is warranted only
                // when BOTH original documents carry the identical CSS-shaped list in direct run
                // formatting AND it is not archived by a tracked run-format change: together,
                // those prove it is shared formatting rather than one side's actual edit.  The
                // recognized syntax is either an unquoted comma-bearing list or one quoted primary
                // followed only by the CSS generic <c>sans-serif</c>; quoted lists with a concrete
                // fallback remain untouched because that fallback is semantically meaningful.  As
                // before, styles, themes, east-Asian fonts, and one-sided lists are excluded.
                // Rewriting a shared CSS font stack to Arial DIVERGES from Word (which keeps the raw stack
                // verbatim), so our runs render a different font than Word's redline. Now that
                // WordCompareFontTableBackfill declares each raw stack with Word's own altName descriptor
                // (the primary family LibreOffice resolves for substitution), the stack rides through
                // unchanged and both sides substitute it identically — the faithful behavior.
                _ = sharedCssFontStacks;

                // Everything cloned above left the namespace declarations of its source part behind;
                // declare them on the output part roots, as Word does (issue #836). Right first: the
                // cloned content came from it, so its prefixes win. Runs last so it sees every part
                // the passes above wrote into.
                CarryUnchangedProjectedStories(wDoc, script, state);
                PartNamespaces.Of(new[] { right, left }).DeclareIn(wDoc);

                RenumberProjectedProperties(wDoc, state);

                // The passes above insert and re-parent properties, rows and table shells at positions
                // each chose locally; put every table, row, pPr and rPr the output holds back into schema
                // sequence (issue #837). Order only — nothing is added or dropped.
                WordprocessingMLUtil.OrderChildrenPerSchema(wDoc);

                // Drawings from both documents now share the story parts, each numbered by its own
                // source: give each its own wp:docPr id and each part one v:shapetype per id (issue #860).
                // It adds no names, so it needs no declarations; after the namespace pass so that pass
                // sees only the parts the render loaded, not the story parts this one reads.
                DrawingIds.MakeUnique(wDoc);

                // Paragraph ids likewise: a paragraph replaced whole keeps the source paraId in both its deleted and
                // its inserted copy, and merged comments bring ids from another package. Last, after every pass that
                // clones or mints one (issue #1170).
                ParagraphIds.MakeUnique(wDoc);
            }
            var rendered = streamDoc.GetModifiedWmlDocument();
            return settings.NormalizeRevisionAuthors
                ? NormalizeRevisionAuthors(rendered, settings.AuthorForRevisions)
                : rendered;
        }
    }

    /// <summary>The elements whose last paragraph has no paragraph after it to join.</summary>
    private static readonly HashSet<XName> Stories = new()
        { W.body, W.tc, W.hdr, W.ftr, W.footnote, W.endnote, W.txbxContent };

    /// <summary>
    /// Move the paragraph-mark revisions of a story's trailing paragraphs up by one paragraph when only one side has
    /// those paragraphs. A deleted or inserted mark joins its paragraph with the one after it (ECMA-376 17.13.5.15,
    /// 17.13.5.20), and a story's last mark has none after it: it cannot go, and a consumer that resolves the revision
    /// leaves an empty paragraph. So the kept paragraph in front of them is marked, and the last paragraph keeps a live
    /// mark with the properties each side's story ends with. Runs once list ids are final, as it copies properties.
    /// </summary>
    private static void KeepStoriesLastMarks(MainDocumentPart main, RenderState state)
    {
        // The inputs' own pending marks are theirs to place.
        if (state.Settings.PreserveInputRevisions)
            return;
        foreach (var part in RevisionBearingParts(main).Where(p => p is not WordprocessingCommentsPart))
        {
            bool changed = false;
            foreach (var story in part.GetXDocument().Descendants().Where(e => Stories.Contains(e.Name)).ToList())
                changed |= KeepStorysLastMark(story, state);
            if (changed)
                part.PutXDocument();
        }
    }

    private static bool KeepStorysLastMark(XElement story, RenderState state)
    {
        // Bookmark ends only one side has go with the paragraphs. One both sides keep between them stays where it is.
        var blocks = story.Elements().Where(e => e.Name != W.sectPr &&
            !((e.Name == W.ins || e.Name == W.del) && e.Elements().All(IsBlockLevelMarker))).ToList();
        int end = blocks.FindLastIndex(e => !IsBlockLevelMarker(e));
        if (end < 0 || MarkOf(blocks[end]) is not { } mark || (mark.Name != W.ins && mark.Name != W.del) ||
            !state.IsOwnRevision(mark))
            return false;
        int k = end;
        while (k >= 0 && MarkOf(blocks[k])?.Name == mark.Name)
            k--;
        if (k < 0 || blocks[k].Name != W.p || MarkOf(blocks[k]) is not null)
            return false;
        // Text that would outlive its paragraph's mark: that mark is an input's own pending one, stamped like this one.
        var (goes, moves) = mark.Name == W.del ? (W.del, W.moveFrom) : (W.ins, W.moveTo);
        if (blocks.Skip(k + 1).Take(end - k).Descendants(W.r).Any(run => !run.Ancestors().Any(e => e.Name == goes || e.Name == moves)))
            return false;

        var (kept, last) = (blocks[k], blocks[end]);
        var (keptPPr, lastPPr) = (kept.Element(W.pPr), last.Element(W.pPr)!);
        if (keptPPr?.Element(W.sectPr) is not null || lastPPr.Element(W.sectPr) is not null)
            return false;
        bool deleted = mark.Name == W.del;
        var (left, right) = deleted ? (Current(lastPPr), Current(keptPPr)) : (Original(keptPPr), Current(lastPPr));
        bool differs = !IrHasher.CanonicalHash(PPrForCompare(left)).Equals(IrHasher.CanonicalHash(PPrForCompare(right)));
        bool markDiffers = !IrHasher.CanonicalHash(MarkRPrForCompare(left)).Equals(IrHasher.CanonicalHash(MarkRPrForCompare(right)));
        // Properties that the settings keep out of the revisions could not be given back.
        if ((differs || markDiffers) && !state.Settings.TrackParagraphFormatChanges ||
            markDiffers && !state.Settings.TrackParagraphMarkFormatChanges || differs && !PPrChangeDiffers(left, right, state))
            return false;

        if (markDiffers)
            StampMarkRPrChange(right, left, state);
        if (differs)
            right.Add(new XElement(W.pPrChange, state.RevisionAttributes(), PPrForCompare(left)));
        lastPPr.Remove();
        if (right.HasElements)
            last.AddFirst(right);
        // The last mark has the kept one's history now. Rejecting it here would bring the inserted mark back to life.
        if (!deleted)
            keptPPr?.Elements(W.rPr).Elements(W.rPrChange).Remove();
        MarkParagraphMark(kept, deleted ? RevKind.Del : RevKind.Ins, state);
        return true;

        static XElement? MarkOf(XElement block) => block.Name != W.p ? null : block.Element(W.pPr)?.Element(W.rPr)?.Elements()
            .FirstOrDefault(e => e.Name == W.ins || e.Name == W.del || e.Name == W.moveFrom || e.Name == W.moveTo);

        // The properties a paragraph has now, or had before the change it records.
        static XElement Current(XElement? pPr) => Of(pPr, pPr?.Element(W.rPr));
        static XElement Original(XElement? pPr) => Of(
            pPr?.Element(W.pPrChange) is { } change ? change.Element(W.pPr) : pPr,
            pPr?.Element(W.rPr)?.Element(W.rPrChange) is { } markChange ? markChange.Element(W.rPr) : pPr?.Element(W.rPr));
        static XElement Of(XElement? properties, XElement? markProperties)
        {
            var pPr = PPrForCompare(properties);
            pPr.Elements(W.numPr).Elements(W.numberingChange).Remove();
            var rPr = MarkRPrForCompare(new XElement(W.pPr, markProperties));
            if (rPr.HasElements)
                pPr.Add(rPr);
            return pPr;
        }
    }

    /// <summary>
    /// Stamp <paramref name="author"/> onto the <c>w:author</c> of every tracked-revision element in every
    /// XML part of <paramref name="doc"/>, collapsing the output to a single revision author. Renderers that
    /// color tracked changes by author (LibreOffice) then show one color, matching Word's single-author
    /// compare output — instead of a second color leaking from input revisions preserved under their
    /// original author (<see cref="IrDiffSettings.PreserveInputRevisions"/>). Comment authors
    /// (<c>w:comment</c>) are deliberately left untouched — a comment is not a tracked change. A pure
    /// byte→byte package rewrite that never touches revision STRUCTURE, so the accept ≡ right / reject ≡ left
    /// contract is unaffected (author is presentation metadata).
    /// </summary>
    private static WmlDocument NormalizeRevisionAuthors(WmlDocument doc, string author)
    {
        using var streamDoc = new OpenXmlMemoryStreamDocument(doc);
        using (var wDoc = streamDoc.GetMeasuredWordprocessingDocument())
        {
            var main = wDoc.MainDocumentPart;
            if (main is null)
                return doc;
            foreach (var part in RevisionBearingParts(main))
            {
                XDocument xdoc;
                try
                {
                    xdoc = part.GetXDocument();
                }
                catch (System.Xml.XmlException)
                {
                    continue;   // a malformed auxiliary part carries no revision authors — skip it
                }
                if (xdoc.Root is null)
                    continue;
                bool touched = false;
                foreach (var el in xdoc.Descendants())
                {
                    if (el.Name == W.comment)
                        continue;
                    var attr = el.Attribute(W.author);
                    if (attr != null && attr.Value != author)
                    {
                        // Every WML element carrying a w:author attribute IS a tracked-change / range /
                        // property-change marker except w:comment (excluded above), so an unconditional set
                        // over these story parts is correct and complete.
                        attr.Value = author;
                        touched = true;
                    }
                }
                if (touched)
                    part.PutXDocument();
            }
        }
        return streamDoc.GetModifiedWmlDocument();
    }

    /// <summary>The wordprocessing STORY parts that can carry tracked-revision <c>w:author</c> markup — the
    /// main document plus its headers, footers, footnotes, endnotes, and comments — each once. Chart,
    /// customXml, SmartArt, and embedding parts are deliberately excluded (no revision authors, and some are
    /// not plain XML the reader can parse).</summary>
    private static IEnumerable<OpenXmlPart> RevisionBearingParts(MainDocumentPart main)
    {
        yield return main;
        foreach (var h in main.HeaderParts)
            yield return h;
        foreach (var f in main.FooterParts)
            yield return f;
        if (main.FootnotesPart is { } fn)
            yield return fn;
        if (main.EndnotesPart is { } en)
            yield return en;
        if (main.WordprocessingCommentsPart is { } cm)
            yield return cm;
    }

    /// <summary>
    /// Projects the narrowly malformed, shared CSS-like direct font-list shapes described at the
    /// call site to LibreOffice's reliable sans-serif fallback.  This runs after all renderer
    /// package work has completed so it cannot influence edit alignment, source provenance, or
    /// style/numbering reconciliation.
    /// </summary>
    private static void ProjectSharedCssFontStacks(
        MainDocumentPart outputMain,
        HashSet<string> sharedStacks)
    {
        if (sharedStacks.Count == 0)
            return;

        var output = outputMain.GetXDocument();
        // A run-format revision's current rPr becomes the accepted document.  Projecting its font
        // would therefore leak the renderer fallback into that accepted result (and empirically
        // breaks the accepted-output oracle). Exclude only the exact stack recorded by such a
        // revision; unrelated format revisions remain harmless.
        sharedStacks.RemoveWhere(stack => output.Descendants(W.rPrChange)
            .Descendants(W.rFonts)
            .Any(fonts => IsExactFontTriplet(fonts, stack)));
        if (sharedStacks.Count == 0)
            return;

        var changed = false;
        foreach (var fonts in output.Descendants(W.rFonts))
        {
            // Limit the projection to direct run properties.  A style/default/theme carrying a
            // similarly-shaped value is semantically broader and has not earned this workaround.
            if (fonts.Parent?.Name != W.rPr || fonts.Parent.Parent?.Name != W.r)
                continue;

            var ascii = (string?)fonts.Attribute(W.ascii);
            if (ascii is null || !sharedStacks.Contains(ascii) || !IsExactFontTriplet(fonts, ascii))
                continue;

            fonts.SetAttributeValue(W.ascii, "Arial");
            fonts.SetAttributeValue(W.hAnsi, "Arial");
            fonts.SetAttributeValue(W.cs, "Arial");
            changed = true;
        }

        if (changed)
            outputMain.PutXDocument();
    }

    /// <summary>Returns exact direct-run font triplets that use one of the narrowly supported
    /// CSS-like font-list syntaxes. Exact matching is deliberate: different fallback ordering,
    /// a concrete fallback after a quoted primary, or a one-sided occurrence must not opt a
    /// document into the renderer compatibility projection.</summary>
    private static HashSet<string> DirectCssFontStacks(MainDocumentPart main)
    {
        var stacks = new HashSet<string>(StringComparer.Ordinal);
        foreach (var run in main.GetXDocument().Descendants(W.r))
        {
            var fonts = run.Element(W.rPr)?.Element(W.rFonts);
            var ascii = (string?)fonts?.Attribute(W.ascii);
            if (ascii is not null && fonts is not null && IsExactFontTriplet(fonts, ascii) &&
                IsCssFontStackWithArialFallback(ascii))
                stacks.Add(ascii);
        }
        return stacks;
    }

    private static bool IsExactFontTriplet(XElement fonts, string face)
        => (string?)fonts.Attribute(W.ascii) == face &&
           (string?)fonts.Attribute(W.hAnsi) == face &&
           (string?)fonts.Attribute(W.cs) == face;

    private static bool IsUnquotedCssFontStack(string value)
    {
        var first = value.TrimStart();
        return first.Length > 1 && first.IndexOf(',') > 0 && first[0] is not '\'' and not '\"';
    }

    /// <summary>
    /// Recognizes the one quoted CSS-family shape that has no concrete fallback to preserve:
    /// <c>"Primary", sans-serif</c> (or its single-quoted equivalent).  It deliberately declines
    /// multiple quoted names, explicit secondary faces such as <c>"Calibri", Arial, sans-serif</c>,
    /// malformed quoting, and non-sans generic families.  Those are not interchangeable with the
    /// renderer's Arial/Liberation Sans compatibility fallback.
    /// </summary>
    private static bool IsQuotedPrimaryWithOnlyGenericSansFallback(string value)
    {
        var trimmed = value.Trim();
        if (trimmed.Length < 5 || trimmed[0] is not '\'' and not '\"')
            return false;

        var quote = trimmed[0];
        int closingQuote = trimmed.IndexOf(quote, 1);
        if (closingQuote <= 1)
            return false;

        var remainder = trimmed[(closingQuote + 1)..].TrimStart();
        if (!remainder.StartsWith(",", StringComparison.Ordinal))
            return false;

        return string.Equals(remainder[1..].Trim(), "sans-serif", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsCssFontStackWithArialFallback(string value)
        => IsUnquotedCssFontStack(value) || IsQuotedPrimaryWithOnlyGenericSansFallback(value);

    /// <summary>
    /// Import media (and hyperlink/external relationships) referenced by RIGHT-sourced clones into the output's
    /// LEFT-based main part, remapping the cloned elements' relationship ids IN PLACE. Extracted from
    /// <see cref="Render"/> so the composite renderer can run the same proven import per-reviewer (each reviewer
    /// package supplies its own clones). A no-op when there are no media-bearing clones or no right main part.
    /// </summary>
    internal static void ImportRightSourcedMedia(
        IReadOnlyList<XElement> rightClones, OpenXmlPart outputPart, OpenXmlPart? sourcePart,
        OpenXmlMemoryStreamDocument leftStreamDoc, OpenXmlMemoryStreamDocument rightStreamDoc)
    {
        if (sourcePart == null || rightClones.Count == 0)
            return;

        // (1) Import hyperlink/external relationships (e.g. w:hyperlink/@r:id targets) the right clones reference
        // but the left package lacks — these are NOT parts, so the part-copy path below skips them; recreate them
        // with the SAME id where free so the cloned r:id resolves.
        ImportHyperlinkAndExternalRelationships(rightClones, outputPart, sourcePart);

        // (2) Import media PARTS (image embeds, diagram data) and remap their r:ids in place, using the stream
        // documents' own packages directly (the wrapper's package is the authoritative writable one — not the
        // reflection-based OpenXmlPackage.GetPackage()).
        var leftPkgPart = leftStreamDoc.GetPackage().GetPart(outputPart.Uri);
        var rightPkgPart = rightStreamDoc.GetPackage().GetPart(sourcePart.Uri);
        // skipHeaderFooterReferences: a right-cloned Equal block can carry an inner w:sectPr whose
        // w:headerReference/w:footerReference r:ids would otherwise drag the RIGHT's header/footer parts in
        // as P<guid> duplicates. Those scopes are not diffed; the LEFT package's parts (same r:ids — shared
        // base) are authoritative, so the cloned references already resolve there. Media (drawings) still import.
        foreach (var clone in rightClones)
            PackageMerge.MoveRelatedPartsToDestination(
                rightPkgPart, leftPkgPart, clone, skipDanglingRelationships: true,
                skipHeaderFooterReferences: true);
    }

    // ----------------------------------------------------------------- block-op dispatch

    /// <summary>
    /// Render a sequence of block ops with Microsoft Word's replace-gap arrangement, decoded from
    /// Word's own compare output as a purely STRUCTURAL grammar (no content-similarity choice):
    /// <list type="number">
    /// <item>ORDER: within one gap all inserted blocks render before all deleted ones (Word emits
    /// the new content first, the struck old content after it), each under its own tracked
    /// paragraph mark (¶INS / ¶DEL).</item>
    /// <item>SHARED PILCROWS: fusion (a mixed ins+del paragraph) and live (unmarked) paragraph
    /// marks exist only where the gap reaches the END of its story — the story's final pilcrow is
    /// immutable — or via the empty-paragraph tail chain below. An interior wordful↔wordful
    /// replace always stays fully separate marked paragraphs.</item>
    /// <item>PAIRING: scanning backward from the gap's right edge, the final base/next paragraphs
    /// pair structurally when the gap ends the story (virtually, when one side ends with a table);
    /// further pairs chain only while the candidates are paragraphs, OPENING solely on an
    /// empty↔empty pair and CONTINUING while at least one side is empty. Tables block the chain.</item>
    /// <item>EMISSION per shared pair, head-most first: the unshared next items (¶INS), then the
    /// pair's next-side runs FUSED into the first unshared deleted paragraph (which keeps its own
    /// pPr and ¶DEL mark), then the remaining unshared deleted items (¶DEL), then the pair's
    /// base-side runs under the SHARED unmarked pilcrow. With no unshared deletes the two members
    /// share one paragraph outright. No fusion across a leading deleted table — the next side then
    /// closes with its own ¶INS.</item>
    /// <item>pPr DISCIPLINE: a shared-pilcrow paragraph carries the NEXT side's direct paragraph
    /// props (minus a style reference neither document defines), with <c>w:pPrChange</c>
    /// recording the base side's when they differ; marked paragraphs keep their own side's pPr and
    /// never a pPrChange.</item>
    /// </list>
    /// Accept ≡ right and reject ≡ left hold by pilcrow arithmetic: reject removes ¶INS pilcrows,
    /// accept removes ¶DEL pilcrows, shared pilcrows survive both. Fusion mutates the inserted
    /// paragraph IN PLACE (it may be registered as a right-sourced clone for the post-assembly
    /// media/relationship import — the registered instance must stay the live tree node); deleted
    /// blocks are left-sourced and safe to consume. Guards: a paragraph whose pPr carries an
    /// inline <c>w:sectPr</c>, or that carries a page break, never fuses or swaps pPr (a deleted
    /// page break must keep paginating). Proof: DocxDiffGapArrangementTests, DocxDiffWordShapeTests.
    /// </summary>
    internal static void RenderBlockOpsWordShaped(
        IEnumerable<IrEditOp> ops, RenderState state, List<XElement> sink)
    {
        var opList = ops as IReadOnlyList<IrEditOp> ?? ops.ToList();
        state.IndexEditedMoves(opList);
        // Bookmarks and comment ranges written between this stream's blocks (rule N3 keeps them out of the
        // ops; issue #1149) go back around the blocks they bracket: see PlanBlockLevelMarkers.
        var markers = PlanBlockLevelMarkers(opList, state);
        int gap = 0;
        bool gapHasOps = false;

        // The trailing section-break op renders nothing (last-section metadata is preserved on the
        // package separately), so it is transparent for the story-end test: a gap flushed by it — or
        // by the end of the op list — reaches the story end.
        int lastRenderableIndex = opList.Count - 1;
        while (lastRenderableIndex >= 0 && IsSectionBreakOp(opList[lastRenderableIndex], state))
            lastRenderableIndex--;

        // A gap's start markers go out when its first op is reached, before anything of the gap renders; its end
        // markers after the gap has flushed (with the start ones, if the gap had no op).
        void CloseGap()
        {
            if (markers is null)
                return;
            if (!gapHasOps)
                sink.AddRange(BlockMarkerPlan.Of(markers.GapStart, gap));
            sink.AddRange(BlockMarkerPlan.Of(markers.GapEnd, gap));
            gap++;
            gapHasOps = false;
        }
        foreach (var step in IrBodyPlacement.Steps(opList, state.Settings.RenderMoves && !state.IsComposite))
        {
            var op = opList[step.Start];
            bool twoSided = !step.IsGap && markers is not null && OpIsTwoSided(op);
            if (markers is not null && !twoSided && !gapHasOps)
            {
                sink.AddRange(BlockMarkerPlan.Of(markers.GapStart, gap));
                gapHasOps = true;
            }
            if (step.IsGap)
            {
                var inserted = RenderGapGroups(step.Side(opList, IrEditOpKind.InsertBlock), state, markers);
                var deleted = RenderGapGroups(step.Side(opList, IrEditOpKind.DeleteBlock), state, markers);
                EmitGapArranged(inserted, deleted, step.End > lastRenderableIndex, state, sink);
                continue;
            }
            if (twoSided)
                CloseGap();
            sink.AddRange(PrefixOf(op, markers, state));
            int start = sink.Count;
            RenderBlockOp(op, state, sink);
            ApplyCommentAttachments(op, state, sink, start);
        }
        CloseGap();
        if (opList.SelectMany(op => OpSourceBlocks(op, state).Left).FirstOrDefault()?.Parent is { } story)
            sink.AddRange(SharedRemovals(story, state));

        // Whether an op consumes blocks of both documents (a gap boundary for the marker placement).
        bool OpIsTwoSided(IrEditOp op)
        {
            var (left, right) = OpSourceBlocks(op, state);
            return left.Count > 0 && right.Count > 0;
        }
    }

    /// <summary>One gap op's rendered elements plus the facts the arrangement grammar keys on.</summary>
    private sealed class GapGroup
    {
        public required List<XElement> Elements { get; init; }

        /// <summary>The single rendered <c>w:p</c>, when this group is exactly one paragraph.</summary>
        public XElement? Paragraph { get; init; }

        /// <summary>Exactly one paragraph, with no inline <c>w:sectPr</c> and no page break — the only
        /// shape the pilcrow pairing may fuse or unmark (tables, SDT envelopes, multi-element groups
        /// and section/page carriers all block the chain and stay fully marked).</summary>
        public bool IsPlainParagraph { get; init; }

        /// <summary>Any non-whitespace visible text (<c>w:t</c>/<c>w:delText</c>). A break-only
        /// paragraph counts as empty for the chain rule.</summary>
        public bool Wordful { get; init; }

        /// <summary>Block-level markers that sit in front of this op's block on its side only (issue #1149),
        /// emitted ahead of <see cref="Elements"/>.</summary>
        public List<XElement> Markers { get; init; } = NoMarkers;
    }

    /// <summary>The shared empty marker list of a gap group with none; never added to.</summary>
    private static readonly List<XElement> NoMarkers = new();

    /// <summary>What goes out in front of an op's block: its block-level markers, and the pending removals both documents
    /// carry there, unless an unchanged block keeps its whole original, which holds them.</summary>
    private static List<XElement> PrefixOf(IrEditOp op, BlockMarkerPlan? markers, RenderState state)
    {
        var prefix = markers?.PrefixOf(op) ?? NoMarkers;
        if (state.SharedRemovals is null || OpSourceBlocks(op, state) is not { Left: [var left, ..], Right: var right } ||
            !state.SharedRemovals.ContainsKey(left))
            return prefix;
        bool keepsWholeOriginal = op.Kind == IrEditOpKind.EqualBlock &&
            state.SharedPreservedGroup(left, right[0])?.Count == state.LeftPreservedOriginals![left].Count;
        return keepsWholeOriginal ? prefix : SharedRemovals(left, state).Concat(prefix).ToList();
    }

    /// <summary>The pending removals both documents carry in front of <paramref name="block"/> of the original, or at
    /// the end of the story it is (<see cref="IrPreservedSources.SharedRemovals"/>).</summary>
    private static List<XElement> SharedRemovals(XElement block, RenderState state)
    {
        if (state.SharedRemovals?.GetValueOrDefault(block) is not { } originals)
            return NoMarkers;
        return originals.Where(o => !state.AcceptedMoveBlocks.Contains(o))
            .Select(removal => StripUnids(NormalizePreservedClone(WithoutOutlivingMarks(removal), state))).ToList();
    }

    /// <summary>Give each move range in <paramref name="story"/> its one end. Word can close a range at the start of the
    /// block after it, and the blocks are drawn one by one, some of them as accepted, so an end can be missing, repeated or
    /// left without its start. A start with nothing moved behind it goes too.</summary>
    private static void PairMoveRanges(List<XElement> story)
    {
        foreach (var (start, end, moved) in new[] { (W.moveFromRangeStart, W.moveFromRangeEnd, W.moveFrom), (W.moveToRangeStart, W.moveToRangeEnd, W.moveTo) })
        {
            // The ranges still open, each with the last paragraph it moves; only the latest one can still grow.
            var open = new List<(XElement Start, XElement? Paragraph)>();
            foreach (var e in story.SelectMany(block => block.DescendantsAndSelf()).ToList())
                if (e.Name == start)
                    open.Add((e, null));
                else if (e.Name == moved && open.Count > 0)
                    open[^1] = (open[^1].Start, e.Ancestors(W.p).FirstOrDefault() ?? open[^1].Paragraph);
                else if (e.Name == end && open.RemoveAll(range => (string?)range.Start.Attribute(W.id) == (string?)e.Attribute(W.id)) == 0)
                    Remove(e);
            foreach (var (opened, paragraph) in open)
                if (paragraph is null)
                    Remove(opened);
                else if (paragraph.Parent is null)
                    story.Insert(story.IndexOf(paragraph) + 1, new XElement(end, opened.Attribute(W.id)));
                else
                    paragraph.AddAfterSelf(new XElement(end, opened.Attribute(W.id)));
        }

        void Remove(XElement marker)
        {
            if (marker.Parent is null)
                story.Remove(marker);
            else
                marker.Remove();
        }
    }

    private static List<GapGroup> RenderGapGroups(IEnumerable<IrEditOp> ops, RenderState state, BlockMarkerPlan? markers)
    {
        var groups = new List<GapGroup>();
        foreach (var op in ops)
        {
            var els = new List<XElement>();
            RenderBlockOp(op, state, els);
            var prefix = PrefixOf(op, markers, state);
            if (els.Count == 0 && prefix.Count == 0)
                continue; // a section-break op renders nothing
            var para = els.Count == 1 && els[0].Name == W.p ? els[0] : null;
            bool plain = para is not null &&
                para.Element(W.pPr)?.Element(W.sectPr) is null &&
                !GapParagraphCarriesPageBreak(para);
            groups.Add(new GapGroup
            {
                Elements = els,
                Paragraph = para,
                IsPlainParagraph = plain,
                Wordful = para is null || ParagraphHasVisibleContent(para),
                Markers = prefix,
            });
        }
        return groups;
    }

    /// <summary>Word keeps a deleted page break PAGINATING: the carrier paragraph stays standalone so
    /// the following struck content still starts its own page — it never fuses or loses its mark.</summary>
    private static bool GapParagraphCarriesPageBreak(XElement p) =>
        p.Element(W.pPr)?.Element(W.pageBreakBefore) is not null ||
        p.Descendants(W.br).Any(b => (string?)b.Attribute(W.type) == "page");

    /// <summary>"Wordful" for the pilcrow-pairing chain: any visible content — non-whitespace text,
    /// math, a drawing/object/picture, or a symbol. A paragraph carrying only breaks or invisible
    /// markers (bookmarks, comment ranges) counts as EMPTY for the chain rule, exactly like a truly
    /// blank one.</summary>
    private static bool ParagraphHasVisibleContent(XElement p) =>
        p.Descendants().Any(e =>
            ((e.Name == W.t || e.Name == W.delText) && !string.IsNullOrWhiteSpace(e.Value)) ||
            e.Name == W.sym || e.Name == W.drawing || e.Name == W._object || e.Name == W.pict ||
            e.Name.Namespace == M.m);

    /// <summary>
    /// Arrange one gap's rendered insert/delete groups per the decoded replace-gap grammar (see
    /// <see cref="RenderBlockOpsWordShaped"/>): backward pilcrow pairing (structural final pair at
    /// story end, empty-opening chain), then per-pair emission with fusion and shared unmarked
    /// pilcrows; everything outside a pair stays a fully marked ¶INS / ¶DEL block, inserts first.
    /// </summary>
    // Never JIT-optimized (issue #925): with the .NET 10 JIT's induction-variable optimization on, this method's
    // index arithmetic is miscompiled — it throws ArgumentOutOfRangeException or arranges the gap wrongly on
    // inputs it handles correctly unoptimized. ReadyToRun images and any host that keeps the method hot run it
    // fully optimized, so the release CLI and long-running servers broke while tier-0 test runs passed.
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoOptimization)]
    private static void EmitGapArranged(
        List<GapGroup> insGroups, List<GapGroup> delGroups, bool storyEnd,
        RenderState state, List<XElement> sink)
    {
        // A block-level marker that one side has in front of a block inside the gap (issue #1149) goes out in
        // front of the output paragraph that holds that block's content on that side: a group that stays a
        // paragraph of its own takes its markers with it (Emit), and a pair member's go in front of the fused or
        // shared paragraph its content ends up in. So markers never change the pairing, which pairs exactly as for
        // a gap without them (issue #1183); in each view the marker still sits at the boundary in front of its
        // block, since everything the pairing emits between it and that block belongs to the other view.
        void Emit(GapGroup g)
        {
            sink.AddRange(g.Markers);
            sink.AddRange(g.Elements);
        }

        // ---- pilcrow pairing. B/N = index into delGroups/insGroups; -1 = virtual (that side ends
        // with a table at the story end, so the other side's final pilcrow is retained alone).
        var pairs = new List<(int B, int N)>();
        int bi = delGroups.Count - 1;
        int ni = insGroups.Count - 1;
        if (storyEnd)
        {
            // Structural final pair: both stories end with a plain paragraph. Fully-deleted
            // TABLES between the fusion site and the shared pilcrow are fine — accept-time
            // paragraph-mark coalescing treats a table it removes entirely as transparent
            // (RevisionProcessor), so the fused inserted runs still land on the live pilcrow.
            // When the boundary is guard-blocked, there is NO pair.
            bool bP = bi >= 0 && delGroups[bi].IsPlainParagraph;
            bool nP = ni >= 0 && insGroups[ni].IsPlainParagraph;
            if (bP && nP)
            {
                pairs.Add((bi, ni));
                bi--;
                ni--;
            }
            else if (nP && bi >= 0 && insGroups[ni].Wordful &&
                     IsWholeTableGroup(delGroups[bi]) && delGroups[0].IsPlainParagraph)
            {
                // VIRTUAL structural pair (decoded from Word's compare output): the base story
                // physically ENDS with a table, so no live pilcrow may follow it — a live empty
                // there survives BOTH accept and reject, and reject would strand it after the
                // restored table. Word still pairs: the last next paragraph's runs fuse into the
                // FIRST deleted paragraph, the whole base side stays marked (¶DEL paragraphs,
                // deleted tables), and the NEXT side's final pilcrow is retained AFTER the deleted
                // table as an empty paragraph. Word leaves that pilcrow LIVE and tolerates its own
                // reject infidelity (base + one stray trailing empty); our exact contract marks it
                // ¶INS instead — reject removes it (reject ≡ left), accept keeps it and the fused
                // inserted runs coalesce forward onto it across the fully-deleted chain
                // (accept ≡ right) — while rendering identically (an empty final line).
                for (int k = 0; k < ni; k++)
                    Emit(insGroups[k]);
                var insEl = insGroups[ni].Paragraph!;
                var nextPPr = DetachNextSidePPr(insEl, state);
                var firstDel = delGroups[0].Paragraph!;
                state.KeepMediaRegistrationToCurrentChildren(insEl);
                if (firstDel.Element(W.pPr) is { } delPPr)
                {
                    delPPr.Remove();
                    insEl.AddFirst(delPPr);
                }
                foreach (var child in firstDel.Elements().ToList())
                {
                    child.Remove();
                    insEl.Add(child);
                }
                sink.AddRange(delGroups[0].Markers);
                sink.AddRange(insGroups[ni].Markers);
                sink.Add(insEl);
                for (int k = 1; k < delGroups.Count; k++)
                    Emit(delGroups[k]);
                sink.Add(BuildInsertedTailPilcrow(nextPPr, state));
                return;
            }
            else if (nP && bi >= 0 && !insGroups[ni].Wordful && IsWholeTableGroup(delGroups[bi]))
            {
                // The same virtual pair with an EMPTY final next paragraph: there are no runs to
                // fuse, so the next side's final pilcrow simply lands AFTER the deleted table (Word
                // keeps it live there; our contract keeps its ¶INS mark — reject removes it,
                // accept keeps it — rendering the same trailing empty line). Every other insert
                // stays ahead of the deletions, exactly as in the fused shape above.
                for (int k = 0; k < ni; k++)
                    Emit(insGroups[k]);
                foreach (var g in delGroups)
                    Emit(g);
                Emit(insGroups[ni]);
                return;
            }
        }
        if (storyEnd)
        {
            // STORY END. The structural pair does not by itself open a chain: further pairs OPEN only
            // on an empty↔empty candidate and CONTINUE while at least one side is empty. A structural
            // pair with a WORDFUL member on either side blocks the chain outright (decoded from Word's
            // compare output): behind a wordful final paragraph the words sit between that pilcrow
            // and the previous one, so no earlier pilcrow can pair.
            bool chain = false;
            bool blocked = pairs.Count == 1 &&
                (delGroups[pairs[0].B].Wordful || insGroups[pairs[0].N].Wordful);
            while (!blocked && bi >= 0 && ni >= 0)
            {
                if (!delGroups[bi].IsPlainParagraph || !insGroups[ni].IsPlainParagraph)
                    break;
                bool baseEmpty = !delGroups[bi].Wordful;
                bool nextEmpty = !insGroups[ni].Wordful;
                if (!chain)
                {
                    if (baseEmpty && nextEmpty)
                        chain = true;
                    else
                        break;
                }
                else if (!(baseEmpty || nextEmpty))
                {
                    break;
                }
                pairs.Add((bi, ni));
                bi--;
                ni--;
            }
        }
        else
        {
            // INTERIOR region (it ends at a shared block, not the story end). Decoded from Word's
            // compare output across every such region of the reference corpus that ends with a blank
            // on both sides (331 of 334 follow it): the chain OPENS on that empty↔empty pair and walks
            // backwards while the BASE member is empty — a wordful NEXT member is fine, its runs fuse
            // into the first deleted paragraph — but a wordful base member facing an empty next member
            // CANCELS the whole chain (Word keeps every mark: the base paragraph stays ¶DEL whole and
            // the next blanks ¶INS). At a wordful↔wordful stop the chain survives only when the
            // paragraphs left over before it balance; a fused next member needs a deleted paragraph
            // to host its runs, or the chain is cancelled too. A table or break carrier on either side
            // simply stops the walk.
            if (bi >= 0 && ni >= 0 && delGroups[bi].IsPlainParagraph && insGroups[ni].IsPlainParagraph &&
                !delGroups[bi].Wordful && !insGroups[ni].Wordful)
            {
                var chainPairs = new List<(int B, int N)>();
                bool keep = true, fusion = false, stoppedAtWordful = false;
                int cb = bi, cn = ni;
                chainPairs.Add((cb, cn));
                cb--;
                cn--;
                while (cb >= 0 && cn >= 0)
                {
                    if (!delGroups[cb].IsPlainParagraph || !insGroups[cn].IsPlainParagraph)
                        break;
                    if (!delGroups[cb].Wordful)
                    {
                        if (insGroups[cn].Wordful)
                            fusion = true;
                        chainPairs.Add((cb, cn));
                        cb--;
                        cn--;
                        continue;
                    }
                    if (!insGroups[cn].Wordful)
                    {
                        keep = false;
                        break;
                    }
                    stoppedAtWordful = true;
                    break;
                }
                if (keep && fusion)
                    keep = cb >= 0 && delGroups[0].IsPlainParagraph && delGroups[0].Wordful;
                if (keep && stoppedAtWordful)
                {
                    int remainingBase = 0, remainingNext = 0;
                    for (int k = 0; k <= cb; k++)
                        if (!IsWholeTableGroup(delGroups[k]))
                            remainingBase++;
                    for (int k = 0; k <= cn; k++)
                        if (!IsWholeTableGroup(insGroups[k]))
                            remainingNext++;
                    keep = remainingBase == remainingNext;
                }
                if (keep)
                {
                    pairs.AddRange(chainPairs);
                    bi = cb;
                    ni = cn;
                }
            }
        }
        pairs.Reverse(); // head-most first

        // Fusability veto: only the HEAD pair's segment can contain unshared deleted items, and
        // when the pair's next member is wordful its runs must fuse into the FIRST of them. If that
        // fusion target is a table or a section/page-break carrier, fusing would swallow the break
        // (or the table would orphan the inserted runs), and leaving the shared pilcrow live
        // without the fusion breaks the pilcrow arithmetic (accept would keep a stray empty
        // paragraph). Abandon the pairing outright: the gap emits fully marked, which is exactly
        // the shape the guards produced before.
        if (pairs.Count > 0)
        {
            var (pb0, pn0) = pairs[0];
            if (pb0 > 0 && pn0 >= 0 && insGroups[pn0].Wordful && !delGroups[0].IsPlainParagraph)
                pairs.Clear();
        }

        // ---- emission
        int bStart = 0, nStart = 0;
        foreach (var (pb, pn) in pairs)
        {
            for (int k = nStart; k < pn; k++)
                Emit(insGroups[k]);
            var delItems = new List<GapGroup>();
            for (int k = bStart; k < pb; k++)
                delItems.Add(delGroups[k]);

            var sharedIns = insGroups[pn];
            var sharedDel = delGroups[pb];
            bool fuseIns = sharedIns.Wordful;
            // (A leading deleted TABLE or break-carrier as the fusion target was vetoed above —
            // Word's own shape there keeps the next side's ¶INS and tolerates a stray live empty
            // on accept, an infidelity we deliberately do not reproduce.)

            if (fuseIns && delItems.Count > 0)
            {
                // Fuse the pair's next-side runs into the FIRST unshared deleted paragraph, which
                // keeps its own pPr (¶DEL mark + base props). The inserted paragraph is mutated in
                // place — it may be a registered right-sourced clone.
                var insEl = sharedIns.Paragraph!;
                var nextPPr = DetachNextSidePPr(insEl, state);
                var firstDel = delItems[0].Paragraph!;
                state.KeepMediaRegistrationToCurrentChildren(insEl);
                if (firstDel.Element(W.pPr) is { } delPPr)
                {
                    delPPr.Remove();
                    insEl.AddFirst(delPPr);
                }
                foreach (var child in firstDel.Elements().ToList())
                {
                    child.Remove();
                    insEl.Add(child);
                }
                sink.AddRange(delItems[0].Markers);
                sink.AddRange(sharedIns.Markers);
                sink.Add(insEl);
                for (int k = 1; k < delItems.Count; k++)
                    Emit(delItems[k]);
                sink.AddRange(sharedDel.Markers);
                EmitSharedBasePilcrow(sharedDel, nextPPr, state, sink);
            }
            else if (fuseIns)
            {
                // No unshared deletes: the two members share ONE paragraph under an unmarked pilcrow.
                var insEl = sharedIns.Paragraph!;
                var nextPPr = DetachNextSidePPr(insEl, state);
                var delEl = sharedDel.Paragraph!;
                var basePPr = delEl.Element(W.pPr);
                state.KeepMediaRegistrationToCurrentChildren(insEl);
                foreach (var child in delEl.Elements().Where(e => e.Name != W.pPr).ToList())
                {
                    child.Remove();
                    insEl.Add(child);
                }
                ApplySharedPilcrowPPr(insEl, nextPPr, basePPr, state);
                sink.AddRange(sharedDel.Markers);
                sink.AddRange(sharedIns.Markers);
                sink.Add(insEl);
            }
            else
            {
                // The pair's next member is (visibly) EMPTY: its pilcrow is the shared one and the
                // base member carries it alone. Its element is NOT emitted — but any children it
                // does carry (inserted breaks, bookmarks, comment-range markers) must ride into
                // the shared paragraph, ahead of the deleted runs, or they would be silently lost.
                foreach (var g in delItems)
                    Emit(g);
                var insEl = sharedIns.Paragraph!;
                var nextPPr = DetachNextSidePPr(insEl, state);
                var carried = insEl.Elements().Where(e => e.Name != W.pPr).ToList();
                foreach (var child in carried)
                    child.Remove();
                sink.AddRange(sharedDel.Markers);
                sink.AddRange(sharedIns.Markers);
                EmitSharedBasePilcrow(sharedDel, nextPPr, state, sink);
                if (carried.Count > 0)
                {
                    var sharedEl = sink[^1];
                    var afterPPr = sharedEl.Element(W.pPr);
                    if (afterPPr is not null)
                        afterPPr.AddAfterSelf(carried);
                    else
                        sharedEl.AddFirst(carried);
                }
            }
            bStart = pb + 1;
            nStart = pn + 1;
        }

        // Terminal (anchored) part: everything marked, inserts first.
        for (int k = nStart; k < insGroups.Count; k++)
            Emit(insGroups[k]);
        for (int k = bStart; k < delGroups.Count; k++)
            Emit(delGroups[k]);
    }

    /// <summary>A gap group that renders exactly one whole table — the shape the virtual structural
    /// pair keys on (the base story physically ends with a table).</summary>
    private static bool IsWholeTableGroup(GapGroup g) =>
        g.Elements.Count == 1 && g.Elements[0].Name == W.tbl;

    /// <summary>The virtual pair's tail: the NEXT side's final pilcrow as an empty paragraph whose
    /// mark is tracked-inserted (¶INS), carrying the next paragraph's own pPr and — like every
    /// marked paragraph — no pPrChange.</summary>
    private static XElement BuildInsertedTailPilcrow(XElement? nextPPr, RenderState state)
    {
        var pPr = nextPPr is null ? new XElement(W.pPr) : new XElement(nextPPr);
        var rPr = pPr.Element(W.rPr);
        if (rPr is null)
        {
            rPr = new XElement(W.rPr);
            pPr.Add(rPr); // rPr follows the paragraph-property children in CT_PPr order
        }
        rPr.AddFirst(new XElement(W.ins, state.RevisionAttributes()));
        return new XElement(W.p, pPr);
    }

    /// <summary>Detach and clean the inserted paragraph's pPr for use on a shared pilcrow: strip the
    /// mark-ins (the pilcrow is no longer inserted), engine bookkeeping, and a style reference
    /// neither document defines. Returns null when nothing survives.</summary>
    private static XElement? DetachNextSidePPr(XElement insEl, RenderState state)
    {
        XElement? nextPPr = null;
        if (insEl.Element(W.pPr) is { } insSrc)
        {
            nextPPr = StripUnids(new XElement(insSrc));
            nextPPr.Elements(W.rPr).Elements(W.ins).Remove();
            nextPPr.Elements(W.rPr).Where(r => !r.HasElements && !r.HasAttributes).Remove();
            DropUnresolvableStyleRef(nextPPr, state);
            if (!nextPPr.HasElements && !nextPPr.HasAttributes)
                nextPPr = null;
            insSrc.Remove();
        }
        return nextPPr;
    }

    /// <summary>Emit the pair's base paragraph under the SHARED (unmarked) pilcrow: its deleted runs
    /// stay, its ¶DEL mark is removed, and it adopts the next side's pPr with <c>w:pPrChange</c>
    /// recording its own when they differ.</summary>
    private static void EmitSharedBasePilcrow(
        GapGroup sharedDel, XElement? nextPPr, RenderState state, List<XElement> sink)
    {
        var el = sharedDel.Paragraph!;
        el.Element(W.pPr)?.Element(W.rPr)?.Elements(W.del).Remove();
        var basePPr = el.Element(W.pPr);
        ApplySharedPilcrowPPr(el, nextPPr, basePPr, state);
        sink.Add(el);
    }

    /// <summary>
    /// Stamp the shared-pilcrow paragraph's pPr: the NEXT side's direct props are current, with
    /// <c>w:pPrChange</c> recording the BASE side's when their comparable projections differ (gated
    /// on <see cref="IrDiffSettings.TrackParagraphFormatChanges"/>). A base pPr carrying an inline
    /// <c>w:sectPr</c> is never replaced (that would silently move a section break) — it only loses
    /// its tracked mark.
    /// </summary>
    private static void ApplySharedPilcrowPPr(
        XElement el, XElement? nextPPr, XElement? basePPr, RenderState state)
    {
        if (basePPr is not null && basePPr.Element(W.sectPr) is not null)
            return;

        // The SAME policy-gated comparison as every other surviving-pilcrow path (PPrChangeDiffers):
        // an earlier decode suppressed the empty-archive stamp here, but the reference compare output
        // DOES stamp a shared-pilcrow pPrChange with an empty <w:pPr/> inner when the pair's modeled
        // properties differ and the base side simply had none to restore (re-decoded 2026-07-27,
        // "no-pPr base ↔ spacing-carrying next" replace-gap pair) — the earlier evidence pairs were
        // modeled-EQUAL, which this comparison now reports directly.
        bool differs = state.Settings.TrackParagraphFormatChanges &&
            PPrChangeDiffers(basePPr, nextPPr, state);

        var archived = differs
            ? StripUnids(new XElement(W.pPr,
                  basePPr?.Attributes() ?? Enumerable.Empty<XAttribute>(),
                  basePPr?.Elements().Where(e =>
                      e.Name != W.rPr && e.Name != W.sectPr && e.Name != W.pPrChange)
                      ?? Enumerable.Empty<XElement>()))
            : null;

        // The shared mark is the next side's: where the base side's mark differs, record it as the mark's own
        // run-property change, as every other surviving-pilcrow path does (issue #1794).
        bool markDiffers = state.Settings.TrackParagraphFormatChanges && state.Settings.TrackParagraphMarkFormatChanges &&
            !IrHasher.CanonicalHash(MarkRPrForCompare(basePPr)).Equals(IrHasher.CanonicalHash(MarkRPrForCompare(nextPPr)));

        basePPr?.Remove();
        XElement? pPr = nextPPr is null ? null : new XElement(nextPPr);
        if (markDiffers)
        {
            pPr ??= new XElement(W.pPr);
            StampMarkRPrChange(pPr, basePPr, state);
        }
        if (archived is not null)
        {
            pPr ??= new XElement(W.pPr);
            pPr.Elements(W.pPrChange).Remove();
            pPr.Add(new XElement(W.pPrChange, state.RevisionAttributes(), archived));
        }
        if (pPr is not null)
            el.AddFirst(pPr);
    }

    internal static void RenderBlockOp(IrEditOp op, RenderState state, List<XElement> sink, XElement? acceptedCopy = null)
    {
        // A block-level content control owns a non-run OOXML envelope (`w:sdtPr`, `w:sdtEndPr`, nesting,
        // bindings, locks, etc.). It cannot be reconstructed safely from independent paragraph/table ops.
        // Route every operation through the atomic envelope renderer before the generic block dispatch.
        if (IsBlockSdtOp(op, state))
        {
            RenderBlockSdtOp(op, state, sink);
            return;
        }

        // A standalone trailing section-break block (a `sec:` anchor, an IrSectionBreak) is last-section page
        // METADATA, not body content. Its `w:sectPr` is a direct w:body child that must be the LAST element —
        // we preserve the LEFT package's own trailing sectPr separately, so emitting this block here would put
        // a SECOND (mis-ordered) sectPr in the body (schema-invalid). Skip it in every op kind. (Equal/Insert/
        // Delete/Modify of a section break carries no revisable text, so the body-text invariant is unaffected;
        // native section-property revision markup, w:sectPrChange, is Task 4.)
        if (IsSectionBreakOp(op, state))
            return;

        switch (op.Kind)
        {
            case IrEditOpKind.EqualBlock:
                // Content-equal: emit the RIGHT block verbatim (accepted-state continuity). In a composite render
                // an EqualBlock is base-sourced — the composite renderer points RightSource at the base for it.
                var equalStart = sink.Count;
                EmitVerbatim(op.RightAnchor, state.RightSource, state, sink, fromRight: true, op.LeftAnchor);
                if (sink.Count == equalStart + 1 && sink[equalStart].Name == W.p)
                    StampResolvedNumberingChange(sink[equalStart], op.LeftAnchor, op.RightAnchor, state);
                ReconcileEqualCopy(op, state, sink, equalStart);
                break;

            case IrEditOpKind.FormatOnlyBlock:
                // Text-equal, block-format-differing. A paragraph stamps per-run w:rPrChange + w:pPrChange;
                // a TABLE stamps the native table-shell property markers (block-format-change family); any
                // other non-paragraph pair falls through to a verbatim right emit.
                if (ResolveBlock(op.RightAnchor, state.RightSource) is IrTable)
                {
                    var formatStart = sink.Count;
                    EmitFormatOnlyTable(op, state, sink);
                    ReconcileEqualCopy(op, state, sink, formatStart);
                }
                else
                    EmitFormatOnlyParagraph(op, state, sink);
                break;

            case IrEditOpKind.InsertBlock:
                // A paragraph that arrived from another block list (into or out of a table cell, issue #887)
                // is the destination half of a relocation: drawn as a native move when moves are reported.
                if (DrawsRelocation(op, state) is { } arrival)
                {
                    EmitMoveDestination(arrival, state, sink);
                    break;
                }
                // A very narrow dirty-left projection is supported here only. Its raw-left candidate is
                // keyed to this exact main-body InsertBlock target; other right-side insert emissions (a
                // replacement half, move destination, split member, note/header block, etc.) must remain on
                // the normal accepted-view path.
                EmitWholeBlock(op.RightAnchor, state.RightSource, state, sink, RevKind.Ins, fromRight: true,
                    projectLeftDeletionAsInsertion: true);
                break;

            case IrEditOpKind.DeleteBlock:
                if (DrawsRelocation(op, state) is { } departure)
                {
                    EmitMoveSource(departure, state, sink);
                    break;
                }
                EmitWholeBlock(op.LeftAnchor, state.Left, state, sink, RevKind.Del, fromRight: false);
                break;

            case IrEditOpKind.ModifyBlock:
                RenderModifyBlock(op, state, sink, acceptedCopy);
                break;

            case IrEditOpKind.MoveBlock:
            case IrEditOpKind.MoveModifyBlock:
                // An inline envelope or non-hyperlink field carrier change is structurally inseparable from its
                // paragraph. Do not disguise it as a native move whose destination can slice the carrier: a full
                // delete/insert pair is the only representation that makes both Accept and Reject exact.
                if (op.RequiresWholeParagraphReplace)
                {
                    if (op.IsMoveSource == true)
                        EmitWholeBlock(op.LeftAnchor, state.Left, state, sink, RevKind.Del, fromRight: false);
                    else
                        EmitWholeBlock(op.RightAnchor, state.RightSource, state, sink, RevKind.Ins, fromRight: true, acceptedCopy: acceptedCopy);
                    break;
                }
                // When move rendering is OFF (the DetectMoves=false analogue), a move is projected as a plain
                // delete-here + insert-there pair: the SOURCE op (left anchor) emits a whole-block del, the
                // DESTINATION op (right anchor) a whole-block ins. With move rendering ON, emit NATIVE move
                // markup: source → moveFromRange + w:moveFrom; destination → moveToRange + w:moveTo.
                // A MoveModify paragraph moves only the text its two sides share; its edit is a deletion at the
                // source and an insertion at the destination, outside the move ranges (MarkMoveHalf, issue
                // #1716). The destination never holds deleted text, which a consumer rejecting a nested deletion
                // separately would leave behind (issue #359). Both halves share a deterministic w:name keyed by
                // MoveGroupId.
                if (!state.Settings.RenderMoves)
                {
                    if (op.IsMoveSource == true)
                        EmitWholeBlock(op.LeftAnchor, state.Left, state, sink, RevKind.Del, fromRight: false);
                    else
                        EmitWholeBlock(op.RightAnchor, state.RightSource, state, sink, RevKind.Ins, fromRight: true);
                }
                else if (op.IsMoveSource == true)
                {
                    EmitMoveSource(op, state, sink);
                }
                else
                {
                    EmitMoveDestination(op, state, sink);
                }
                break;

            case IrEditOpKind.SplitBlock:
                RenderSplitBlock(op, state, sink);
                break;

            case IrEditOpKind.MergeBlock:
                RenderMergeBlock(op, state, sink);
                break;

            case IrEditOpKind.CrossParagraphRunBlock:
                RenderCrossParagraphRun(op, state, sink);
                break;
        }
    }

    internal static void ApplyCommentAttachments(IrEditOp op, RenderState state, List<XElement> sink, int start)
    {
        if (sink.Count == start + 1 && sink[start].Name == W.p)
            ApplyParagraphCommentAttachments(sink[start], op.LeftAnchor, state);
    }

    // An unchanged container is copied as a unit. Its paragraphs correspond in source
    // order, just as they do when carrying markers into the copy.
    private static void ApplyCopiedCommentAttachments(XElement output, XElement? original, RenderState state)
    {
        if (state.CommentAttachments?.HasPlacements != true || original is null || !original.Ancestors(W.body).Any()) return;
        var source = original.Descendants(W.p).ToList();
        var copies = output.Descendants(W.p).ToList();
        if (copies.Count != source.Count) return;
        for (int i = 0; i < copies.Count; i++)
            ApplyParagraphCommentAttachments(copies[i],
                state.CommentAttachments.AnchorForCopy((string?)source[i].Attribute(PtOpenXml.Unid)), state);
    }

    private static void ApplyParagraphCommentAttachments(XElement paragraph, string? anchor, RenderState state)
    {
        if (state.CommentAttachments?.For(anchor) is not { } placements) return;
        var savedAuthor = state.AuthorOverride;
        var fromBase = placements.Where(p => p.View != IrCommentAttachments.View.Revised)
            .Select(p => p.Id).ToHashSet(StringComparer.Ordinal);
        if (fromBase.Count != 0)
            CarryMissingComments(new[] { paragraph }, SourceElement(anchor, state.Left), originalView: true,
                textBoxes: false, nextId: state.NextId, notCarried: id => !fromBase.Contains(id));
        foreach (var (id, view, author) in placements)
        {
            state.AuthorOverride = author ?? state.AttachmentAuthor ?? savedAuthor;
            var kind = view == IrCommentAttachments.View.Revised ? RevKind.Ins : RevKind.Del;
            var markers = paragraph.Descendants().Where(e => IsCommentMarker(e) && e.Ancestors(W.p).FirstOrDefault() == paragraph &&
                (string?)e.Attribute(W.id) == id && IsRunLevelCommentMarker(e)).ToList();
            foreach (var marker in markers)
                if (view == IrCommentAttachments.View.Both)
                    LiftCommentMarkerBare(marker);
                else if (CommentMarkerView(marker) is null)
                    WrapMarkerInRevision(marker, kind, state);
        }
        state.AuthorOverride = savedAuthor;
    }

    /// <summary>An equal or format-only block is emitted as the revised document's copy. Restore missing
    /// comment markers in equal paragraphs and reconcile markers between container blocks.</summary>
    private static void ReconcileEqualCopy(IrEditOp op, RenderState state, List<XElement> sink, int start)
    {
        if (sink.Count != start + 1)
            return;
        var left = SourceElement(op.LeftAnchor, state.Left);
        CarryMissingComments(sink[start], left, state.NextId);
        ReconcileSectionBreaks(sink[start], left, state);
        ReconcileEqualMarkers(sink[start], left, SourceElement(op.RightAnchor, state.RightSource), state);
    }

    /// <summary>Put the original's markers back into a block, row or cell emitted as the revised document's copy of
    /// <paramref name="left"/> because the IR found the two equal: the bookmarks in its paragraphs under names the
    /// revised document does not use (<see cref="CarryOriginalOnlyBookmarks"/>), and both sides' markers between its
    /// blocks (<see cref="ReconcileEqualContainerMarkers"/>). An unchanged row or cell of an edited table is such a copy
    /// as much as an unchanged table is (issue #1957).</summary>
    private static void ReconcileEqualMarkers(XElement emitted, XElement? left, XElement? right, RenderState state)
    {
        CarryOriginalOnlyBookmarks(emitted, left, state);
        if (emitted.Name != W.p)
            ReconcileEqualContainerMarkers(emitted, left, right, state);
    }

    /// <summary>
    /// A paired block is emitted as the revised document's copy, so each section break inside it carries the
    /// revision's section properties. Its header/footer references go back to the original's: the header/footer
    /// planner binds every section whose story differs from the one the original references there, and the
    /// revision's relationship ids name parts of the other package. Properties that differ in any way are
    /// archived in <c>w:sectPrChange</c> under either format-comparison policy, as on the trailing section.
    /// </summary>
    private static void ReconcileSectionBreaks(XElement output, XElement? original, RenderState state)
    {
        var outputBreaks = BlockMetadataOps.SectionBreaks(output).ToList();
        var originalBreaks = outputBreaks.Count == 0 || original is null ? null : BlockMetadataOps.SectionBreaks(original).ToList();
        if (originalBreaks?.Count != outputBreaks.Count)
            return;
        foreach (var (sectPr, left) in outputBreaks.Zip(originalBreaks))
        {
            sectPr.Elements().Where(IsStoryReference).Remove();
            sectPr.AddFirst(left.Elements().Where(IsStoryReference).Select(e => StripUnids(new XElement(e))));
            if (state.Settings.TrackSectionFormatChanges && sectPr.Element(W.sectPrChange) is null &&
                SectPrPropsDiffer(left, sectPr))
                ApplySectPrChange(sectPr, left, sectPr, state);
        }
    }

    /// <summary>Whether either side of an operation resolves to an atomic block wrapper (a block-level content
    /// control or <c>w:customXml</c> element).</summary>
    private static bool IsBlockSdtOp(IrEditOp op, RenderState state) =>
        (op.LeftAnchor is { } left && ResolveBlock(left, state.Left) is IrSdtBlock) ||
        (op.RightAnchor is { } right && ResolveBlock(right, state.RightSource) is IrSdtBlock);

    /// <summary>
    /// Render a block wrapper (<c>w:sdt</c> or <c>w:customXml</c>) as a single ownership unit.  Native
    /// custom-XML range revisions toggle the wrapper itself, while normal whole-block run/paragraph/table
    /// marking toggles its payload. Both layers are required: Word's custom-XML deletion range accepts by
    /// COLLAPSING a wrapper to its content, not by deleting that content, so a range-only representation would
    /// leak a deleted wrapper's text. Any change inside a wrapper therefore replaces the whole wrapper.
    /// </summary>
    private static void RenderBlockSdtOp(IrEditOp op, RenderState state, List<XElement> sink)
    {
        switch (op.Kind)
        {
            case IrEditOpKind.EqualBlock:
            {
                var start = sink.Count;
                EmitVerbatim(op.RightAnchor, state.RightSource, state, sink, fromRight: true, op.LeftAnchor);
                ReconcileEqualCopy(op, state, sink, start);
                return;
            }

            case IrEditOpKind.FormatOnlyBlock:
            {
                var start = sink.Count;
                EmitVerbatim(op.RightAnchor, state.RightSource, state, sink, fromRight: true);
                ReconcileEqualCopy(op, state, sink, start);
                return;
            }

            case IrEditOpKind.InsertBlock:
                EmitWholeSdt(op.RightAnchor, state.RightSource, state, sink, RevKind.Ins, fromRight: true);
                return;

            case IrEditOpKind.DeleteBlock:
                EmitWholeSdt(op.LeftAnchor, state.Left, state, sink, RevKind.Del, fromRight: false);
                return;

            case IrEditOpKind.ModifyBlock:
                if (op.WrapperOps is { } childOps && EmitModifiedWrapper(op, childOps, state, sink))
                    return;
                EmitWholeSdt(op.LeftAnchor, state.Left, state, sink, RevKind.Del, fromRight: false);
                EmitWholeSdt(op.RightAnchor, state.RightSource, state, sink, RevKind.Ins, fromRight: true);
                return;

            case IrEditOpKind.MoveBlock:
            case IrEditOpKind.MoveModifyBlock:
                // The aligner deliberately lowers SDT relocations to delete+insert. Keep this defensive
                // projection too so an old/corrupt script can never emit a native move around an SDT envelope.
                if (op.IsMoveSource == true)
                    EmitWholeSdt(op.LeftAnchor, state.Left, state, sink, RevKind.Del, fromRight: false);
                else
                    EmitWholeSdt(op.RightAnchor, state.RightSource, state, sink, RevKind.Ins, fromRight: true);
                return;

            default:
                // Split/merge operations are paragraph-only by construction. A malformed SDT-bearing op
                // degrades to the same reversible old/new envelope pair as a generic structural replacement.
                if (op.LeftAnchor is not null)
                    EmitWholeSdt(op.LeftAnchor, state.Left, state, sink, RevKind.Del, fromRight: false);
                if (op.RightAnchor is not null)
                    EmitWholeSdt(op.RightAnchor, state.RightSource, state, sink, RevKind.Ins, fromRight: true);
                return;
        }
    }

    /// <summary>
    /// Render a wrapper pair whose own markup is unchanged (issue #1143): ONE copy of the right wrapper's shell
    /// (its attributes and <c>w:sdtPr</c>/<c>w:sdtEndPr</c>, or <c>w:customXmlPr</c>) around its children's
    /// ops, rendered with the dispatch a table cell's blocks use. The shell is identical on both sides, so it
    /// needs no revision mark; accept and reject resolve only the children. Returns false, rendering nothing,
    /// when either side's source element is unavailable, so the caller falls back to whole-wrapper replacement.
    /// </summary>
    internal static bool EmitModifiedWrapper(
        IrEditOp op, IrNodeList<IrEditOp> childOps, RenderState state, List<XElement> sink,
        List<XElement>? composedChildren = null)
    {
        var right = SourceElement(op.RightAnchor, state.RightSource);
        if (right is null || BlockWrapperContent(right) is not { } rightContent ||
            SourceElement(op.LeftAnchor, state.Left) is not { } left || BlockWrapperContent(left) is null)
            return false;

        var children = composedChildren ?? new List<XElement>();
        if (composedChildren is null)
            RenderBlockOpsWordShaped(childOps, state, children);

        XElement ShellClone(XElement part)
        {
            var clone = StripUnids(new XElement(part));
            state.RegisterMediaReferences(clone);
            return clone;
        }

        var shell = new XElement(right.Name,
            right.Attributes().Where(a => a.Name.Namespace != PtOpenXml.pt && a.Name != PtOpenXml.Unid));
        if (right.Name == W.customXml)
        {
            foreach (var pr in right.Elements(W.customXmlPr))
                shell.Add(ShellClone(pr));
            shell.Add(children);
        }
        else
        {
            foreach (var part in right.Elements())
                shell.Add(part == rightContent
                    ? new XElement(W.sdtContent,
                        rightContent.Attributes().Where(a => a.Name.Namespace != PtOpenXml.pt && a.Name != PtOpenXml.Unid),
                        children)
                    : ShellClone(part));
        }
        sink.Add(shell);
        return true;
    }

    // ----------------------------------------------------------------- split / merge markup (M2.6)

    /// <summary>
    /// Render a 1:N paragraph split as the ANCHORED-SPLIT shape (spec §3.3): emit N paragraphs, each
    /// carrying the corresponding RIGHT member's pPr and the segment diff's run content (built by the
    /// shared <see cref="BuildTokenOpContent"/> span walk over the LEFT slice vs the member). Paragraphs
    /// 0..N-2 get an INSERTED paragraph mark (<see cref="MarkParagraphMark"/>, <see cref="RevKind.Ins"/> —
    /// the new pilcrows the split introduced); the LAST paragraph's mark is the original left pilcrow's
    /// role and stays unmarked. ACCEPT keeps the marks → the N right paragraphs. REJECT removes each
    /// inserted mark — RevisionProcessor merges a reject-removed mark's paragraph into the NEXT one — so
    /// paragraphs 0..N-1 re-fuse, and the rejected per-segment ins/del restore the LEFT slices: the
    /// single LEFT paragraph reconstructs. Slice token lists retain the source paragraph's absolute rendering
    /// positions, so the FULL left paragraph's <see cref="SourceRunModel"/> serves every segment.
    /// Falls back to conservative whole-block del(left)+ins(members) when a source is missing.
    /// </summary>
    private static void RenderSplitBlock(IrEditOp op, RenderState state, List<XElement> sink)
    {
        var leftPara = SourceElement(op.LeftAnchor, state.Left);
        if (leftPara == null || op.SplitMergeAnchors is not { } anchors || op.SegmentDiffs is not { } diffs
            || anchors.Count != diffs.Count)
        {
            EmitWholeBlock(op.LeftAnchor, state.Left, state, sink, RevKind.Del, fromRight: false);
            if (op.SplitMergeAnchors is { } fallbackAnchors)
                foreach (var a in fallbackAnchors)
                    EmitWholeBlock(a, state.RightSource, state, sink, RevKind.Ins, fromRight: true);
            return;
        }

        var leftRuns = new SourceRunModel(leftPara);
        var leftTokens = ParagraphRenderTokens(op.LeftAnchor, state.Left, state.Settings);

        int offset = 0;
        for (int s = 0; s < anchors.Count; s++)
        {
            var member = IrBodyPlacement.Member(op, s);
            var diff = diffs[s];
            int sliceLen = SegmentSliceLength(diff, leftSide: true);
            var slice = SubTokens(leftTokens, offset, sliceLen);
            offset += sliceLen;

            var memberPara = SourceElement(member.Right, state.RightSource);
            if (memberPara == null)
            {
                EmitWholeBlock(anchors[s], state.RightSource, state, sink, RevKind.Ins, fromRight: true);
                continue;
            }
            var memberTokens = ParagraphRenderTokens(anchors[s], state.RightSource, state.Settings);
            var rightRuns = new SourceRunModel(memberPara);

            var newPara = new XElement(W.p);
            var rightPPr = memberPara.Element(W.pPr);
            if (rightPPr != null)
                newPara.Add(StripUnids(new XElement(rightPPr)));
            BindChangedDefaultParagraphStyle(newPara, state);
            // The LAST member owns the ORIGINAL left pilcrow (its mark stays unmarked), so it is the
            // paired-paragraph analogue: stamp pPrChange/mark-rPr history against the left paragraph
            // (reference compare output does — the ¶INS members are new paragraphs and carry none).
            if (member.LeftMark)
                ApplyBlockFormatChanges(newPara, leftPara, memberPara, state);
            newPara.Add(BuildTokenOpContent(diff, slice, memberTokens, leftRuns, rightRuns, state, syncSourceBoundaries: true));
            if (!member.LeftMark)
                MarkParagraphMark(newPara, RevKind.Ins, state); // the new pilcrow (RevKind.Ins — spec §3.3 nit)
            sink.Add(newPara);
        }
    }

    /// <summary>
    /// Render an N:1 paragraph merge — the inverse mark shape: emit N paragraphs; paragraphs 0..N-2
    /// carry their LEFT member's pPr (they vanish on accept and must restore left properties on reject)
    /// plus a DELETED paragraph mark (<see cref="RevKind.Del"/>); the LAST paragraph carries the RIGHT
    /// paragraph's pPr (the accepted state). Content per paragraph comes from the stored segment diff
    /// (left-member → right-slice orientation, applied directly by the shared span walk). ACCEPT removes
    /// each deleted mark — merging every paragraph into the next — yielding the single RIGHT paragraph;
    /// REJECT restores the marks and the member content: the N LEFT paragraphs reconstruct.
    /// </summary>
    private static void RenderMergeBlock(IrEditOp op, RenderState state, List<XElement> sink)
    {
        var rightPara = SourceElement(op.RightAnchor, state.RightSource);
        if (rightPara == null || op.SplitMergeAnchors is not { } anchors || op.SegmentDiffs is not { } diffs
            || anchors.Count != diffs.Count)
        {
            if (op.SplitMergeAnchors is { } fallbackAnchors)
                foreach (var a in fallbackAnchors)
                    EmitWholeBlock(a, state.Left, state, sink, RevKind.Del, fromRight: false);
            EmitWholeBlock(op.RightAnchor, state.RightSource, state, sink, RevKind.Ins, fromRight: true);
            return;
        }

        var rightRuns = new SourceRunModel(rightPara);
        var rightTokens = ParagraphRenderTokens(op.RightAnchor, state.RightSource, state.Settings);
        var rightPPr = rightPara.Element(W.pPr);

        int offset = 0;
        for (int m = 0; m < anchors.Count; m++)
        {
            var diff = diffs[m];
            int sliceLen = SegmentSliceLength(diff, leftSide: false);
            var slice = SubTokens(rightTokens, offset, sliceLen);
            offset += sliceLen;

            var memberPara = SourceElement(anchors[m], state.Left);
            if (memberPara == null)
            {
                EmitWholeBlock(anchors[m], state.Left, state, sink, RevKind.Del, fromRight: false);
                continue;
            }
            if (m > 0)
                sink.AddRange(SharedRemovals(memberPara, state));   // the op's prefix holds the first member's.
            var memberTokens = ParagraphRenderTokens(anchors[m], state.Left, state.Settings);
            var leftRuns = new SourceRunModel(memberPara);

            var newPara = new XElement(W.p);
            bool last = IrBodyPlacement.Member(op, m).RightMark;
            var pPrSource = last ? rightPPr : memberPara.Element(W.pPr);
            if (pPrSource != null)
                newPara.Add(StripUnids(new XElement(pPrSource)));
            // The LAST member is the SURVIVING pilcrow (the accepted state's paragraph mark): it is the
            // paired-paragraph analogue and stamps pPrChange/mark-rPr history against its own LEFT
            // member — reference compare output does ("was jc=center" on the merge survivor) — while
            // the ¶DEL members keep their left pPr verbatim and carry none.
            if (last)
                ApplyBlockFormatChanges(newPara, memberPara, rightPara, state);
            newPara.Add(BuildTokenOpContent(diff, memberTokens, slice, leftRuns, rightRuns, state, syncSourceBoundaries: true));
            if (!last)
                MarkParagraphMark(newPara, RevKind.Del, state); // the joining mark accept removes
            sink.Add(newPara);
        }
    }

    /// <summary>A split/merge segment's singular-side slice length, implicit in the diff ops (F3.3):
    /// the LEFT slice of a split diff is Σ non-Insert left lengths; the RIGHT slice of a merge diff
    /// (stored member→slice orientation) is Σ non-Delete right lengths.</summary>
    private static int SegmentSliceLength(IrTokenDiff diff, bool leftSide)
    {
        int n = 0;
        foreach (var o in diff.Ops)
        {
            if (leftSide && o.Kind != IrTokenOpKind.Insert)
                n += o.LeftEnd - o.LeftStart;
            else if (!leftSide && o.Kind != IrTokenOpKind.Delete)
                n += o.RightEnd - o.RightStart;
        }
        return n;
    }

    /// <summary>A contiguous sub-list of a token list. The tokens keep their absolute rendering positions in
    /// the source paragraph, which is what lets a slice compose with the full paragraph's
    /// <see cref="SourceRunModel"/> inside <see cref="BuildTokenOpContent"/>.</summary>
    private static IReadOnlyList<IrDiffToken> SubTokens(IReadOnlyList<IrDiffToken> tokens, int offset, int len)
    {
        var list = new List<IrDiffToken>(len);
        for (int i = offset; i < offset + len && i < tokens.Count; i++)
            list.Add(tokens[i]);
        return list;
    }

    // ------------------------------------------- cross-paragraph token-stream run markup (2026-07-25)

    /// <summary>
    /// Render a run of adjacent word-matched Modified pairs as its factored output paragraphs (the
    /// cross-paragraph token-stream refinement, gated by <see cref="IrDiffSettings.CrossParagraphTokenDiff"/>).
    /// For each <see cref="IrCrossParagraphCell"/> emit ONE <c>w:p</c>:
    /// <list type="bullet">
    /// <item>An EQUAL-mark cell is the paired-paragraph analogue — exactly <see cref="RenderModifiedParagraph"/>'s
    /// recipe: the RIGHT paragraph's pPr (unresolvable style ref dropped) plus
    /// <see cref="ApplyBlockFormatChanges"/> stamping <c>w:pPrChange</c>/mark-rPr history against the cell's
    /// LEFT paragraph, so reject restores the left properties at the property-byte level.</item>
    /// <item>An INSERTED-mark cell mirrors a split member: the RIGHT paragraph's pPr and an inserted
    /// paragraph mark (<see cref="RevKind.Ins"/>) — no property history on a mark that vanishes on reject.</item>
    /// <item>A DELETED-mark cell mirrors a merge member: the LEFT paragraph's pPr and a deleted mark
    /// (<see cref="RevKind.Del"/>) — accept fuses it into the next paragraph, reject restores it whole.</item>
    /// </list>
    /// Cell run content is the slice-relative token diff via the shared <see cref="BuildTokenOpContent"/>
    /// span walk (ins-before-del + rPrChange for free). The segmenter guarantees the LAST cell closes on a
    /// matched Equal pilcrow, so the boundary to the block AFTER the run is never touched. ACCEPT keeps Ins
    /// marks + drops Del marks (fusing) + keeps right slices + drops left → the run's right paragraphs;
    /// REJECT the inverse → its left paragraphs. Falls back to a whole-block del/ins sweep if any cell's
    /// source paragraph is unresolvable (defensive — the anchors come from the same IR).
    /// </summary>
    private static void RenderCrossParagraphRun(IrEditOp op, RenderState state, List<XElement> sink)
    {
        if (op.CrossParagraphCells is not { Count: > 0 } cells)
            return; // the builder never emits a CrossParagraphRunBlock without cells.

        foreach (var cell in cells)
        {
            if ((cell.LeftAnchor != null && SourceElement(cell.LeftAnchor, state.Left) == null) ||
                (cell.RightAnchor != null && SourceElement(cell.RightAnchor, state.RightSource) == null))
            {
                RenderCrossParagraphFallback(cells, state, sink);
                return;
            }
        }

        XElement? lastLeft = null;
        foreach (var cell in cells)
        {
            var leftPara = cell.LeftAnchor is null ? null : SourceElement(cell.LeftAnchor, state.Left);
            var rightPara = cell.RightAnchor is null ? null : SourceElement(cell.RightAnchor, state.RightSource);
            if (leftPara is not null && lastLeft is not null && leftPara != lastLeft)
                sink.AddRange(SharedRemovals(leftPara, state));   // the op's prefix holds the first paragraph's.
            lastLeft = leftPara ?? lastLeft;

            var leftTokens = cell.LeftAnchor is null
                ? (IReadOnlyList<IrDiffToken>)Array.Empty<IrDiffToken>()
                : SubTokens(ParagraphRenderTokens(cell.LeftAnchor, state.Left, state.Settings),
                    cell.LeftSliceStart, cell.LeftSliceLen);
            var rightTokens = cell.RightAnchor is null
                ? (IReadOnlyList<IrDiffToken>)Array.Empty<IrDiffToken>()
                : SubTokens(ParagraphRenderTokens(cell.RightAnchor, state.RightSource, state.Settings),
                    cell.RightSliceStart, cell.RightSliceLen);

            var leftRuns = new SourceRunModel(leftPara ?? new XElement(W.p));
            var rightRuns = new SourceRunModel(rightPara ?? new XElement(W.p));

            var newPara = new XElement(W.p);
            var pPrSource = cell.Mark == IrCrossParagraphMark.Deleted
                ? (leftPara ?? rightPara)   // the paragraph vanishes on accept — keep left props for reject.
                : (rightPara ?? leftPara);  // accepted-state properties (Equal shared pilcrow / Ins split member).
            var pPr = pPrSource?.Element(W.pPr);
            if (pPr != null)
            {
                var stamped = StripUnids(new XElement(pPr));
                // Inserted and deleted cells keep their own paragraph properties.
                if (cell.Mark == IrCrossParagraphMark.Equal)
                    DropUnresolvableStyleRef(stamped, state);
                newPara.Add(stamped);
            }
            if (cell.Mark != IrCrossParagraphMark.Deleted)
                BindChangedDefaultParagraphStyle(newPara, state);
            if (cell.Mark == IrCrossParagraphMark.Equal && leftPara != null && rightPara != null)
                ApplyBlockFormatChanges(newPara, leftPara, rightPara, state);

            newPara.Add(BuildTokenOpContent(cell.Diff, leftTokens, rightTokens, leftRuns, rightRuns, state, syncSourceBoundaries: true));

            switch (cell.Mark)
            {
                case IrCrossParagraphMark.Inserted:
                    MarkParagraphMark(newPara, RevKind.Ins, state);
                    break;
                case IrCrossParagraphMark.Deleted:
                    MarkParagraphMark(newPara, RevKind.Del, state);
                    break;
                // Equal → retained pilcrow, no mark.
            }
            sink.Add(newPara);
        }
    }

    /// <summary>Conservative whole-run fallback: delete every distinct left paragraph and insert every
    /// distinct right paragraph the cells reference (each side in document order) — the shape the ordinary
    /// ModifyBlock fallback produces per pair. Used only when a cell's source paragraph is unresolvable.</summary>
    private static void RenderCrossParagraphFallback(
        IrNodeList<IrCrossParagraphCell> cells, RenderState state, List<XElement> sink)
    {
        var seenLeft = new HashSet<string>(StringComparer.Ordinal);
        foreach (var cell in cells)
            if (cell.LeftAnchor is { } la && seenLeft.Add(la))
                EmitWholeBlock(la, state.Left, state, sink, RevKind.Del, fromRight: false);
        var seenRight = new HashSet<string>(StringComparer.Ordinal);
        foreach (var cell in cells)
            if (cell.RightAnchor is { } ra && seenRight.Add(ra))
                EmitWholeBlock(ra, state.RightSource, state, sink, RevKind.Ins, fromRight: true);
    }

    /// <summary>
    /// A Modified pair. A PARAGRAPH pair with a token diff renders finely (per-span run wrapping). Any other
    /// Modified pair (table, opaque, section break, or a paragraph that somehow lacks a token diff) falls back
    /// to a conservative whole-block del(left)+ins(right) that keeps the invariant — Task 4 refines tables.
    /// </summary>
    private static void RenderModifyBlock(IrEditOp op, RenderState state, List<XElement> sink, XElement? acceptedCopy = null)
    {
        bool leftIsPara = ResolveBlock(op.LeftAnchor, state.Left) is IrParagraph;
        bool rightIsPara = ResolveBlock(op.RightAnchor, state.RightSource) is IrParagraph;

        // Word-parity preservation (issue #517): a MODIFIED right block that carries its own tracked
        // markup cannot ride the fine renderers, which emit the accepted view and would silently drop
        // that markup from the redline — accepting such a redline could never recover the intended
        // final's review state. Lower to the conservative whole-block pair, whose insert side emits
        // the ORIGINAL right element(s) with the foreign markup intact. (PreservedGroup is non-null
        // exactly when the flag is on, LEFT is clean, and this right block's original carries markup.)
        //
        // A group whose only markup is a removed table carried in front of a clean block (issue #866) does not
        // lower: the table is emitted on its own and the block keeps its fine redline.
        var preservedGroup = SourceElement(op.RightAnchor, state.RightSource) is { } preservedRight
            ? state.PreservedGroup(preservedRight)
            : null;
        bool lowerToPreservedReplace = op.RightAnchor is { } rightAnchor && state.PreservedReplacements?.Contains(rightAnchor) == true;
        if (preservedGroup != null && !lowerToPreservedReplace)
            foreach (var carried in preservedGroup.Where(IsCarriedRemovedTable))
                EmitCarriedRemovedTable(carried, state, sink);

        if (op.TokenDiff is { } tokenDiff && leftIsPara && rightIsPara &&
            !IrBodyPlacement.RequiresCopies(op, state.Left, state.RightSource, state.PreservedReplacements))
        {
            // Commented paragraphs render finely too: comment range markers + the commentReference run ride
            // through the token diff as AlwaysKeep zero-width markers (IsAlwaysKeepMarker / WalkRun), then
            // NormalizeComments reconciles them to unique/paired/resolved markup. (Was: bailed to whole-block.)
            if (op.TextboxDiffs is null)
            {
                RenderModifiedParagraph(op, tokenDiff, state, sink);
                return;
            }
            if (RenderModifiedTextboxParagraph(op, tokenDiff, state, sink)) return;
        }

        // A Modified TABLE pair with a nested table diff renders row/cell-precise markup (Task 4).
        if (!lowerToPreservedReplace && op.TableDiff is { } tableDiff &&
            ResolveBlock(op.LeftAnchor, state.Left) is IrTable &&
            ResolveBlock(op.RightAnchor, state.RightSource) is IrTable)
        {
            if (RenderModifiedTable(op, tableDiff, state, sink))
                return;
            // fall through to the conservative fallback if the fine table path bailed
        }

        // Conservative fallback: delete the left block, insert the right block; accept→right, reject→left both hold.
        // The header/footer section map relies on this order: a kept paragraph replaced here keeps its section break
        // in each copy, and IrEditScriptBuilder.MatchSectionBoundaries puts the deleted copy's break before the
        // inserted copy (issue #1805). A missing side (shouldn't happen for Modify) is skipped.
        if (op.LeftAnchor != null)
            EmitWholeBlock(op.LeftAnchor, state.Left, state, sink, RevKind.Del, fromRight: false);
        if (op.RightAnchor != null)
            EmitWholeBlock(op.RightAnchor, state.RightSource, state, sink, RevKind.Ins, fromRight: true, acceptedCopy: acceptedCopy);
    }

    private static bool RenderModifiedTextboxParagraph(
        IrEditOp op, IrTokenDiff tokenDiff, RenderState state, List<XElement> sink)
    {
        var diffs = op.TextboxDiffs!;
        var right = SourceElement(op.RightAnchor, state.RightSource)!;

        // The host's masked textbox tokens preserve each unchanged carrier once, including
        // every physical Choice/Fallback copy. Only its bodies receive the nested revisions.
        var host = new List<XElement>();
        RenderModifiedParagraph(op, tokenDiff, state, host);
        if (host.Count != 1) return false;
        var bodies = IrReader.OutermostTextboxBodies(host[0]).ToArray();
        if (bodies.Length != diffs.Count) return false;
        // The host clone was registered as entirely right-owned. Empty its replaceable bodies,
        // then narrow those registrations to the retained shell before adding mixed-source content.
        foreach (var body in bodies) body.RemoveNodes();
        foreach (var ancestor in bodies.SelectMany(body => body.AncestorsAndSelf().Reverse()).Distinct())
            state.KeepMediaRegistrationToCurrentChildren(ancestor);
        for (int i = 0; i < bodies.Length; i++)
        {
            var children = new List<XElement>();
            RenderBlockOpsWordShaped(diffs[i].Ops, state, children);
            bodies[i].ReplaceNodes(children);
        }
        PartNamespaces.Of(right.AncestorsAndSelf().ToArray()).DeclareIn(host[0]);
        sink.Add(host[0]);
        return true;
    }

    /// <summary>
    /// Render a Modified table pair from its <see cref="IrTableDiff"/> (Task 4): build the new table from the
    /// RIGHT table's shell (tblPr/tblGrid) with rows assembled per <see cref="IrRowOp"/> — EqualRow passthrough,
    /// InsertRow → <c>w:trPr/w:ins</c> + run-wrapped, DeleteRow → <c>w:trPr/w:del</c> + run-wrapped, ModifyRow →
    /// cell-precise via the nested cell/block ops. Returns false (caller falls back) if a needed source row is
    /// unresolvable — the fallback still round-trips.
    /// </summary>
    private static bool RenderModifiedTable(IrEditOp op, IrTableDiff tableDiff, RenderState state, List<XElement> sink)
    {
        var rightTbl = SourceElement(op.RightAnchor, state.RightSource);
        var leftTbl = SourceElement(op.LeftAnchor, state.Left);
        if (rightTbl == null || leftTbl == null || rightTbl.Name != W.tbl || leftTbl.Name != W.tbl)
            return false;

        // A right-only cell is reversible in place only when the renderer can also emit tblGridChange /
        // tcPrChange histories. With table-format tracking disabled, cloning the accepted (right) grid and
        // merely marking the cell w:cellIns would make Reject remove the cell but retain the widened grid and
        // widths. Bail before touching render state so the caller emits the conservative whole-table pair.
        // The same fallback serves a caller who opted out of cell-level revisions (issue #842): Word's compare
        // tracks such a table whole rather than writing w:cellIns/w:cellDel.
        if ((!state.Settings.TrackTableFormatChanges || !state.Settings.TrackCellInsertionsAndDeletions) &&
            tableDiff.RowOps.Any(row =>
                row.Kind == IrRowOpKind.ModifyRow && row.CellOps is { } cells &&
                cells.Any(cell => cell.LeftCellAnchor == null || cell.RightCellAnchor == null)))
            return false;

        // A table whose content controls the rows cannot rebuild is drawn whole, as every surface reports it (issue #1810).
        if (tableDiff.ReplaceWhole)
            return false;

        // Index the source rows by anchor so a row op resolves to its source w:tr.
        var leftIrTable = ResolveBlock(op.LeftAnchor, state.Left) as IrTable;
        var rightIrTable = ResolveBlock(op.RightAnchor, state.RightSource) as IrTable;
        var leftRowsByAnchor = IndexRows(leftIrTable);
        var rightRowsByAnchor = IndexRows(rightIrTable);

        if (leftIrTable is null || rightIrTable is null)
            return false;
        var plan = tableDiff.ControlPlan;
        if (plan is null && (leftIrTable.ControlDigest != default || rightIrTable.ControlDigest != default))
        {
            // An edit script read from JSON carries the public row operations. Bind the same plan to
            // its supplied input documents. A live comparison already planned its layout.
            plan = IrTableControlPlanner.Plan(leftIrTable, rightIrTable, tableDiff.RowOps);
            if (plan is null) return false;
        }
        IReadOnlyList<IrRowOp> rowOps = plan is null ? tableDiff.RowOps :
            plan.Rows.Select(r => tableDiff.RowOps[r.OpIndex]).ToArray();
        var rowControls = BindControlLayout(plan?.Controls, leftIrTable.ChildOrder, rightIrTable.ChildOrder);

        var newTbl = new XElement(W.tbl);
        // Carry the table's non-row prelude (tblPr, tblGrid, …) from the right shell; its controls are rebuilt below.
        foreach (var pre in rightTbl.Elements().Where(e => e.Name != W.tr && e.Name != W.sdt && !IsBlockLevelMarker(e)))
            newTbl.Add(StripUnids(new XElement(pre)));
        // Table-level shell changes (block-format-change family): tblPr / tblGrid.
        ApplyTableLevelShellChanges(newTbl, leftTbl, state);

        // A table-level control that delivers no row is written once, unmarked, where it is right in both views
        // (IrTableDiffer.ControlsInPlace, which the comparison checked; issue #1810). The controls around rows are
        // rebuilt below.
        var extras = new List<(XElement Element, int Before)>();
        if (plan is not null && rightIrTable.ChildOrder is { } order)
            foreach (var control in order.EmptyControls.Where(c => c.Parent < 0))
                if (control.Source.Element is { } source && plan.EmptyControlPositions.TryGetValue(control.FirstMember, out var before))
                    extras.Add((source, before));
        int extrasPlaced = 0;
        void PlaceExtrasBefore(int rowIndex)
        {
            for (; extrasPlaced < extras.Count && extras[extrasPlaced].Before <= rowIndex; extrasPlaced++)
            {
                var extra = StripUnids(new XElement(extras[extrasPlaced].Element));
                state.RegisterMediaReferences(extra);
                newTbl.Add(extra);
            }
        }

        for (int rowIndex = 0; rowIndex < rowOps.Count; rowIndex++)
        {
            var rowOp = rowOps[rowIndex];
            PlaceExtrasBefore(rowIndex);
            switch (rowOp.Kind)
            {
                case IrRowOpKind.EqualRow:
                {
                    if (!rightRowsByAnchor.TryGetValue(rowOp.RightRowAnchor ?? "", out var src)) return false;
                    var row = StripUnids(new XElement(src));
                    state.RegisterMediaReferences(row);
                    // An EqualRow (content-equal) may still carry a trPr/tcPr shell change — track it.
                    if (rowOp.LeftRowAnchor is { } ela && leftRowsByAnchor.TryGetValue(ela, out var eleft))
                    {
                        ApplyRowAndCellShellChanges(row, eleft, state);
                        ReconcileEqualMarkers(row, eleft, src, state);
                    }
                    newTbl.Add(row);
                    break;
                }
                case IrRowOpKind.InsertRow:
                {
                    if (!rightRowsByAnchor.TryGetValue(rowOp.RightRowAnchor ?? "", out var src)) return false;
                    var row = StripUnids(new XElement(src));
                    state.RegisterMediaReferences(row);
                    MarkWholeRow(row, RevKind.Ins, state);
                    newTbl.Add(row);
                    break;
                }
                case IrRowOpKind.DeleteRow:
                {
                    if (!leftRowsByAnchor.TryGetValue(rowOp.LeftRowAnchor ?? "", out var src)) return false;
                    var row = StripUnids(new XElement(src));
                    MarkWholeRow(row, RevKind.Del, state);
                    newTbl.Add(row);
                    break;
                }
                case IrRowOpKind.ModifyRow:
                {
                    if (!rightRowsByAnchor.TryGetValue(rowOp.RightRowAnchor ?? "", out var rightSrc)) return false;
                    XElement? leftRowSrc = rowOp.LeftRowAnchor is { } mla && leftRowsByAnchor.TryGetValue(mla, out var ml) ? ml : null;
                    var cellControls = plan?.Rows[rowIndex] is { Cells: { } cells } rowPlan
                        ? BindControlLayout(cells, leftIrTable.Rows[rowPlan.Left].ChildOrder, rightIrTable.Rows[rowPlan.Right].ChildOrder)
                        : ControlLayout.None;
                    if (!RenderModifyRow(rowOp, rightSrc, leftRowSrc, cellControls, state, newTbl))
                        return false;
                    break;
                }
                case IrRowOpKind.MovedRow:
                {
                    // A relocated exact-content row (the two MovedRow ops carry the left/right anchors). Drawn
                    // the way Word draws a moved row (issue #887): the row deleted at the source and inserted
                    // at the destination, its content moved from / moved to, each half in a named move range
                    // among the table's rows. Without move reporting (or in Consolidate) it is a plain
                    // DeleteRow + InsertRow pair.
                    bool isSource = rowOp.IsMoveSource == true;
                    XElement? src = isSource
                        ? rowOp.LeftRowAnchor is { } lr && leftRowsByAnchor.TryGetValue(lr, out var ms) ? ms : null
                        : rowOp.RightRowAnchor is { } rr && rightRowsByAnchor.TryGetValue(rr, out var md) ? md : null;
                    if (src == null)
                        return false;
                    var row = StripUnids(new XElement(src));
                    if (!isSource)
                        state.RegisterMediaReferences(row);
                    if (state.Settings.RenderMoves && !state.IsComposite && rowOp.MoveGroupId is { } rowGid)
                    {
                        MarkWholeRow(row, isSource ? RevKind.MoveFrom : RevKind.MoveTo, state);
                        var (start, end) = CreateMoveRange(isSource, state.MoveName(rowGid), state);
                        newTbl.Add(start, row, end);
                    }
                    else
                    {
                        MarkWholeRow(row, isSource ? RevKind.Del : RevKind.Ins, state);
                        newTbl.Add(row);
                    }
                    break;
                }
            }
        }

        PlaceExtrasBefore(int.MaxValue);

        if (leftTbl.Elements().Any(IsBlockLevelMarker) || rightTbl.Elements().Any(IsBlockLevelMarker))
        {
            var sources = rowOps.Select(row => (
                row.Kind == IrRowOpKind.MovedRow && row.IsMoveSource != true ? null : leftRowsByAnchor.GetValueOrDefault(row.LeftRowAnchor ?? ""),
                row.Kind == IrRowOpKind.MovedRow && row.IsMoveSource == true ? null : rightRowsByAnchor.GetValueOrDefault(row.RightRowAnchor ?? ""))).ToList();
            if (plan is not null && extras.Count != 0) IncludeEmptyControls(sources, leftIrTable, rightIrTable, plan);
            ReconcileTableStreamMarkers(newTbl, sources, state, extras.Count != 0);
        }
        RewrapInControls(newTbl, W.tr, rowControls, state);
        sink.Add(newTbl);
        return true;
    }

    private static ControlLayout BindControlLayout(IrControlLayout? plan, IrTableOrder? left, IrTableOrder? right)
    {
        return BindControlLayout(plan, id => (id.Left ? left : right)!.Children[id.Entry].Source.Element!);
    }

    private static ControlLayout BindControlLayout(IrControlLayout? plan, Func<IrTableControlId, XElement> source)
    {
        if (plan is null) return ControlLayout.None;
        return new ControlLayout(plan.Chains.Select(chain => chain.Select(source).ToArray()).ToArray(),
            plan.OneSided.ToDictionary(source, id => id.Left),
            plan.Authors?.ToDictionary(p => source(p.Key), p => p.Value));
    }

    /// <summary>
    /// Where each row of a rebuilt table, or cell of a rebuilt row, goes among the content controls that deliver them
    /// (issue #1804): for each child in output order, the source controls around it, outermost first; and the
    /// controls only one side has, true for the original's. A control both sides have is written once, from the
    /// revision.
    /// </summary>
    internal sealed class ControlLayout
    {
        public ControlLayout(XElement[][] chains, Dictionary<XElement, bool> oneSided, Dictionary<XElement, string>? authors = null)
        {
            Chains = chains;
            OneSided = oneSided;
            Authors = authors;
        }

        public XElement[][] Chains { get; }
        public Dictionary<XElement, bool> OneSided { get; }

        /// <summary>The author of each one-sided control's insertion or deletion when it is not the comparison's own:
        /// the reviewer who brought or removed it in a composed table (issue #1810).</summary>
        public Dictionary<XElement, string>? Authors { get; }

        public static readonly ControlLayout None = new(Array.Empty<XElement[]>(), new());
    }

    /// <summary>
    /// Put the rows (or cells) of a rebuilt <paramref name="container"/> into copies of the controls
    /// <paramref name="layout"/> gives them. Every other child (properties, bookmarks, move ranges) stays in place,
    /// inside a control only when the children on both sides of it are. A control only one side has is marked with
    /// the custom-XML ranges Word writes around an inserted or deleted control, so the view without it removes the
    /// control along with its rows or cells, which are marked themselves.
    /// </summary>
    private static void RewrapInControls(XElement container, XName childName, ControlLayout layout, RenderState state)
    {
        if (ReferenceEquals(layout, ControlLayout.None))
            return;
        var nodes = container.Elements().ToList();
        container.RemoveNodes();
        var open = new List<(XElement Source, XElement Content)>();
        var pending = new List<XElement>();
        var envelopes = new List<(XElement Source, XElement Control)>();
        int index = 0;
        foreach (var node in nodes)
        {
            if (node.Name != childName)
            {
                pending.Add(node);
                continue;
            }
            var chain = layout.Chains[index++];
            int common = 0;
            while (common < open.Count && common < chain.Length && open[common].Source == chain[common])
                common++;
            // A move range's end closes with the row before it and its start opens with the row after it, so a range
            // never crosses a control's boundary; anything else stays outside a control the next row leaves.
            AddPending(open.Count == 0 ? container : open[open.Count - 1].Content, pending, MoveRangeEnd);
            open.RemoveRange(common, open.Count - common);
            AddPending(open.Count == 0 ? container : open[open.Count - 1].Content, pending, NotMoveRange);
            for (int level = common; level < chain.Length; level++)
            {
                var source = chain[level];
                bool oneSided = layout.OneSided.TryGetValue(source, out var deleted);
                var control = new XElement(W.sdt,
                    source.Attributes().Where(a => a.Name.Namespace != PtOpenXml.pt && a.Name != PtOpenXml.Unid));
                foreach (var part in source.Elements())
                {
                    if (part.Name == W.sdtContent)
                        continue;
                    var clone = StripUnids(new XElement(part));
                    if (!deleted)
                        state.RegisterMediaReferences(clone);
                    control.Add(clone);
                }
                var content = new XElement(W.sdtContent);
                control.Add(content);
                (open.Count == 0 ? container : open[open.Count - 1].Content).Add(control);
                open.Add((source, content));
                if (oneSided)
                    envelopes.Add((source, control));
            }
            AddPending(open.Count == 0 ? container : open[open.Count - 1].Content, pending, MoveRangeStart);
            pending.Clear();
            (open.Count == 0 ? container : open[open.Count - 1].Content).Add(node);
        }
        AddPending(open.Count == 0 ? container : open[open.Count - 1].Content, pending, MoveRangeEnd);
        foreach (var node in pending)
            if (node.Parent is null)
                container.Add(node);
        var savedAuthor = state.AuthorOverride;
        foreach (var (source, control) in envelopes)
        {
            bool deleted = layout.OneSided[source];
            if (layout.Authors?.TryGetValue(source, out var author) == true)
                state.AuthorOverride = author;
            var (before, after) = Internal.StructuredRevisionOps.AddCrossBoundaryMarkers(control.Element(W.sdtContent)!,
                deleted ? W.customXmlDelRangeStart : W.customXmlInsRangeStart,
                deleted ? W.customXmlDelRangeEnd : W.customXmlInsRangeEnd,
                name => new XElement(name, state.RevisionAttributes()));
            control.AddBeforeSelf(before);
            control.AddAfterSelf(after);
            state.AuthorOverride = savedAuthor;
        }
    }

    private const int NotMoveRange = 0, MoveRangeStart = 1, MoveRangeEnd = 2;

    /// <summary>Add the <paramref name="nodes"/> of one move-range role (<see cref="NotMoveRange"/>,
    /// <see cref="MoveRangeStart"/> or <see cref="MoveRangeEnd"/>) to <paramref name="parent"/>, in order.</summary>
    private static void AddPending(XElement parent, List<XElement> nodes, int role)
    {
        foreach (var node in nodes)
        {
            int nodeRole = node.Name == W.moveFromRangeStart || node.Name == W.moveToRangeStart ? MoveRangeStart
                : node.Name == W.moveFromRangeEnd || node.Name == W.moveToRangeEnd ? MoveRangeEnd : NotMoveRange;
            if (nodeRole == role)
                parent.Add(node);
        }
    }

    /// <summary>A row's cells in source order, including those its content controls deliver, as the reader lists
    /// them.</summary>
    private static List<XElement> RowCells(XElement row) => row.Annotation<IrTableOrder>() is { } order
        ? order.Members.Select(i => order.Children[i].Source.Element!).ToList()
        : DeliveredChildren(row, W.tc);

    /// <summary>A table's rows in source order, including those its content controls deliver.</summary>
    private static List<XElement> TableRows(XElement table) => DeliveredChildren(table, W.tr);

    private static List<XElement> DeliveredChildren(XElement parent, XName name)
    {
        var children = new List<XElement>();
        foreach (var (child, _) in IrReader.TableChildren(parent, name))
            children.Add(child);
        return children;
    }

    /// <summary>Render a ModifyRow: build the new row from the RIGHT row shell, replacing each paired cell's
    /// content per its block ops, and whole-marking an unpaired (column-surplus) cell. When
    /// <paramref name="leftRowSrc"/> is supplied, the row's <c>w:trPr</c> and each paired cell's <c>w:tcPr</c>
    /// shell change is tracked (block-format-change family). Cells that row-level content controls deliver go back
    /// into copies of those controls, as <paramref name="cellControls"/> plans (issue #1804). Returns false to bail
    /// to the caller's fallback if the structure can't be resolved.</summary>
    private static bool RenderModifyRow(IrRowOp rowOp, XElement rightRowSrc, XElement? leftRowSrc, ControlLayout? cellControls,
        RenderState state, XElement newTbl)
    {
        // Without a per-cell op list, emit the right row as-is (content-equal row that fell into a ModifyRow by
        // row-property change only) — still round-trips.
        if (rowOp.CellOps == null)
        {
            var row0 = StripUnids(new XElement(rightRowSrc));
            state.RegisterMediaReferences(row0);
            if (leftRowSrc != null)
            {
                ApplyRowAndCellShellChanges(row0, leftRowSrc, state);
                ReconcileEqualMarkers(row0, leftRowSrc, rightRowSrc, state);
            }
            newTbl.Add(row0);
            return true;
        }

        var rightCells = RowCells(rightRowSrc);
        var leftCells = leftRowSrc is null ? null : RowCells(leftRowSrc);
        // A monotone cell-op sequence is renderable whenever every output (right) cell is represented once
        // and every left cell is represented once. This includes an ordinary-grid insertion at the head or
        // in the middle — build from the accepted right grid, mark only the right-only cell w:cellIns, and
        // let tblGridChange restore the old grid on reject — and a left-only cell (a column the next row
        // no longer has, or a narrower row paired positionally with a wider one): that cell is emitted in
        // its place as the base cell with w:tcPr/w:cellDel and its content struck, so accept removes it
        // and reject restores it. Word's compare output keeps such a surplus base cell in the merged row
        // with its content deleted rather than lowering the whole table to a delete + insert pair.
        if (rowOp.CellOps.Count(c => c.RightCellAnchor != null) != rightCells.Count ||
            (leftCells != null && rowOp.CellOps.Count(c => c.LeftCellAnchor != null) != leftCells.Count) ||
            (leftCells == null && rowOp.CellOps.Any(c => c.RightCellAnchor == null)) || cellControls is null)
            return false;

        // Only the RIGHT-sourced pieces of the row are registered for media import — never the assembled row,
        // which also holds LEFT content (a deleted cell, the struck runs of a paired cell). Importing that
        // against the right package resolved its left relationship ids to whatever right part shared the id
        // (issue #840: a deleted picture became a second endnotes relationship). A paired cell's block ops
        // register their own right clones.
        XElement RightClone(XElement source)
        {
            var clone = StripUnids(new XElement(source));
            state.RegisterMediaReferences(clone);
            return clone;
        }

        // Keep non-marker shell children in place; the shared stream planner tracks bookmarks and comment
        // ranges at the row boundary itself, including when cells are inserted or deleted.
        var rightShell = SplitRowShell(rightRowSrc);
        var newRow = new XElement(W.tr);
        foreach (var pre in rightShell.Properties)
            newRow.Add(RightClone(pre));
        int markersPlaced = 0;
        void PlaceRightMarkersBefore(int rightCellIndex)
        {
            for (; markersPlaced < rightShell.Markers.Count && rightShell.Markers[markersPlaced].CellsBefore <= rightCellIndex; markersPlaced++)
                if (!IsBlockLevelMarker(rightShell.Markers[markersPlaced].Element))
                    newRow.Add(RightClone(rightShell.Markers[markersPlaced].Element));
        }

        int rightIndex = 0;
        int leftIndex = 0;
        foreach (var cellOp in rowOp.CellOps)
        {
            if (cellOp.RightCellAnchor == null)
            {
                // Left-only cell: the base cell survives in place, whole-marked deleted (cellDel + struck
                // content). leftCells is non-null here — the guard above rejects this op without a left row.
                if (leftIndex >= leftCells!.Count)
                    return false;
                var deletedCell = StripUnids(new XElement(leftCells[leftIndex]));
                MarkWholeCell(deletedCell, RevKind.Del, state);
                leftIndex++;
                newRow.Add(deletedCell);
                continue;
            }
            if (rightIndex >= rightCells.Count)
                return false;
            PlaceRightMarkersBefore(rightIndex);
            var cellSrc = rightCells[rightIndex++];
            if (cellOp.LeftCellAnchor == null)
            {
                var insertedCell = StripUnids(new XElement(cellSrc));
                state.RegisterMediaReferences(insertedCell);
                MarkWholeCell(insertedCell, RevKind.Ins, state);
                newRow.Add(insertedCell);
                continue;
            }

            XElement? leftCellSrc = null;
            if (leftCells != null)
            {
                if (leftIndex >= leftCells.Count)
                    return false;
                leftCellSrc = leftCells[leftIndex++];
            }

            // The cell's properties first. Its bookmarks and comment ranges between blocks are content, kept in
            // place among the blocks (issue #1149): the block ops place them, and an unchanged cell keeps its own.
            var newCell = new XElement(W.tc);
            foreach (var pre in cellSrc.Elements().Where(e => !IsBlockContent(e) && !IsBlockLevelMarker(e)))
                newCell.Add(RightClone(pre));
            static bool IsCellContent(XElement e) => IsBlockContent(e) || IsBlockLevelMarker(e);

            if (cellOp.BlockOps != null)
            {
                // Render the cell's block ops with the same dispatch the body uses (paragraph token diffs, etc.).
                var cellSink = new List<XElement>();
                RenderBlockOpsWordShaped(cellOp.BlockOps, state, cellSink);
                // A cell must contain at least one block-level child; if the ops produced none, keep the right
                // cell's content verbatim so the table stays schema-valid.
                if (!cellSink.Any(IsBlockContent))
                {
                    cellSink.Clear();
                    foreach (var b in cellSrc.Elements().Where(IsCellContent))
                        cellSink.Add(RightClone(b));
                }
                newCell.Add(cellSink);
            }
            else
            {
                foreach (var b in cellSrc.Elements().Where(IsCellContent))
                    newCell.Add(RightClone(b));
                ReconcileEqualMarkers(newCell, leftCellSrc, cellSrc, state);
            }
            // Do not compare by output ordinal: a middle cellIns shifts every later right cell.  The
            // monotone differ guarantees leftCellSrc is exactly this paired operation's source cell.
            if (leftCellSrc != null)
                ApplyPairedCellShellChange(newCell, leftCellSrc, state);
            newRow.Add(newCell);
        }
        PlaceRightMarkersBefore(int.MaxValue);
        if (rightRowSrc.Elements().Any(IsBlockLevelMarker) || leftRowSrc?.Elements().Any(IsBlockLevelMarker) == true)
        {
            int l = 0, r = 0;
            var sources = rowOp.CellOps.Select(cell => (
                cell.LeftCellAnchor is null || leftCells is null ? null : leftCells[l++],
                cell.RightCellAnchor is null ? null : rightCells[r++])).ToList();
            ReconcileTableStreamMarkers(newRow, sources, state);
        }
        RewrapInControls(newRow, W.tc, cellControls, state);
        // The paired tcPr histories were applied per cell above; row shells remain one per row.
        if (leftRowSrc != null)
            ApplyRowShellChanges(newRow, leftRowSrc, state);
        newTbl.Add(newRow);
        return true;
    }

    /// <summary>A source row's non-cell children: its properties (<c>w:tblPrEx</c>, <c>w:trPr</c>), and every
    /// other child with the number of cells before it, so a rebuilt row can put it back between the same
    /// cells (issue #864). A content control delivering cells counts as its cells, which are rebuilt with it.</summary>
    private sealed record RowShell(List<XElement> Properties, List<(XElement Element, int CellsBefore)> Markers);

    private static RowShell SplitRowShell(XElement row)
    {
        var shell = new RowShell(new List<XElement>(), new List<(XElement, int)>());
        if (row.Annotation<IrTableOrder>() is { } order)
        {
            foreach (var child in order.Children)
            {
                if (child.Parent >= 0 || child.MemberCount != 0) continue;
                var element = child.Source.Element!;
                if (child.Name == W.tblPrEx || child.Name == W.trPr)
                    shell.Properties.Add(element);
                else
                    shell.Markers.Add((element, child.FirstMember));
            }
        }
        else
            shell.Properties.AddRange(row.Elements().TakeWhile(e => e.Name != W.tc));
        return shell;
    }

    /// <summary>Emit a composed INSERTED cell (column add): clone the inserting reviewer's whole <c>w:tc</c>
    /// under that reviewer's state (author attribution + media bucket), mark it <c>w:tcPr/w:cellIns</c> with
    /// ins-marked content, and append it to <paramref name="newRow"/>. Unresolvable sources emit nothing
    /// (defensive; the merger only records resolvable reviewer cells).</summary>
    private static void EmitComposedInsertedCell(
        IrAuthoredCellOp cellOp, IReadOnlyList<IrDocument> reviewerIrs, RenderState state, XElement newRow)
    {
        if (cellOp.ShellSourceReviewer < 0 || cellOp.ShellSourceReviewer >= reviewerIrs.Count
            || cellOp.ShellRightCellAnchor is not { } anchor
            || FindCellSource(reviewerIrs[cellOp.ShellSourceReviewer], anchor) is not { } src)
            return;

        var newCell = StripUnids(new XElement(src));
        var savedAuthor = state.AuthorOverride;
        var savedSource = state.RightSource;
        var savedId = state.RightSourceId;
        state.AuthorOverride = cellOp.Author;
        state.RightSource = reviewerIrs[cellOp.ShellSourceReviewer];
        state.RightSourceId = cellOp.ShellSourceReviewer;
        state.RegisterMediaReferences(newCell);
        MarkWholeCell(newCell, RevKind.Ins, state);
        state.AuthorOverride = savedAuthor;
        state.RightSource = savedSource;
        state.RightSourceId = savedId;
        newRow.Add(newCell);
    }

    /// <summary>Mark a whole table cell inserted/deleted with Word's native cell-revision marks: a
    /// <c>w:tcPr/w:cellIns</c>|<c>w:cellDel</c> marker (appended in tcPr — the cell-revision marks sit at the
    /// end of the property order) plus every paragraph in the cell run-and-mark wrapped. Accept then removes a
    /// <c>cellDel</c> cell / keeps a <c>cellIns</c> cell bare; reject restores / removes it —
    /// <see cref="RevisionProcessor"/> implements both sides.</summary>
    private static void MarkWholeCell(XElement tc, RevKind kind, RenderState state)
    {
        var tcPr = tc.Element(W.tcPr);
        if (tcPr == null)
        {
            tcPr = new XElement(W.tcPr);
            tc.AddFirst(tcPr);
        }
        tcPr.Elements().Where(e => e.Name == W.cellIns || e.Name == W.cellDel).Remove();
        tcPr.Add(new XElement(kind == RevKind.Ins ? W.cellIns : W.cellDel, state.RevisionAttributes()));
        foreach (var p in tc.Descendants(W.p).ToList())
            MarkWholeParagraph(p, kind, state);
    }

    /// <summary>Mark a whole table row inserted/deleted: a <c>w:trPr/w:ins</c>|<c>w:del</c> marker (APPENDED in
    /// trPr — the row-revision markers are near the end of the property order) plus every paragraph in the row
    /// run-and-mark wrapped. Accept/reject then add/remove the entire row (and the empty-table cleanup drops the
    /// table if it was the last row).</summary>
    private static void MarkWholeRow(XElement tr, RevKind kind, RenderState state)
    {
        var trPr = tr.Element(W.trPr);
        if (trPr == null)
        {
            trPr = new XElement(W.trPr);
            tr.AddFirst(trPr);
        }
        trPr.Elements().Where(e => e.Name == W.ins || e.Name == W.del).Remove();
        // A moved row is deleted at its source and inserted at its destination; its content carries the move.
        trPr.Add(new XElement(kind is RevKind.Ins or RevKind.MoveTo ? W.ins : W.del, state.RevisionAttributes()));
        foreach (var p in tr.Descendants(W.p).ToList())
        {
            if (kind is RevKind.MoveFrom or RevKind.MoveTo)
                MarkWholeParagraphAs(p, kind, state);
            else
                MarkWholeParagraph(p, kind, state);
        }
    }

    // ----------------------------------------------------------------- composed multi-reviewer table (FOLLOW-ON B)

    /// <summary>
    /// Render a COMPOSED multi-reviewer table from <see cref="IrCompositeOp.AuthoredRows"/> (FOLLOW-ON B): a
    /// SINGLE <c>w:tbl</c> built on the BASE table's tblPr/tblGrid, with each row emitted per its
    /// <see cref="IrAuthoredRowOp"/>:
    /// <list type="bullet">
    /// <item><b>EqualRow</b> → the base row verbatim (no revision markup).</item>
    /// <item><b>InsertRow / DeleteRow</b> → swap state to the relocating reviewer and reuse the whole-row
    /// insert/delete markup (the same <see cref="MarkWholeRow"/> the two-way path uses).</item>
    /// <item><b>ModifyRow</b> → a new <c>w:tr</c> from the BASE row's trPr + base cell skeletons
    /// (count-stable; v1 clones the base cell tcPr — guaranteed by the column-structure gate). Per
    /// <see cref="IrAuthoredCellOp"/>: a base passthrough (ComposedBlockOps null) keeps the base cell content
    /// verbatim; otherwise each cell-block composite op renders into the cell sink via
    /// <paramref name="renderOneCompositeBlock"/> (the shared composite-block dispatch — this recursion handles
    /// disjoint multi-author cell paragraphs AND same-cell-paragraph token composition).</item>
    /// </list>
    /// The callback breaks the layering cycle: <see cref="IrCompositeMarkupRenderer"/> owns the composite-op
    /// dispatch and supplies it here so the two-way renderer needs no reference to the composite renderer.
    /// </summary>
    internal static void RenderComposedTable(
        IrCompositeOp op,
        IrDocument baseIr,
        IReadOnlyList<IrDocument> reviewerIrs,
        RenderState state,
        List<XElement> sink,
        Action<IrCompositeOp, IrDocument, IReadOnlyList<IrDocument>, RenderState, List<XElement>> renderOneCompositeBlock)
    {
        var authoredRows = op.AuthoredRows
            ?? throw new DocxodusException("RenderComposedTable requires op.AuthoredRows.");

        var baseTblBlock = ResolveBlock(op.Op.LeftAnchor, baseIr) as IrTable;
        var baseTbl = SourceElement(op.Op.LeftAnchor, baseIr);
        if (baseTblBlock == null || baseTbl == null || baseTbl.Name != W.tbl)
        {
            // Defensive: a composed table op should always resolve its base table. Fall back to the merged
            // diff via the single-reviewer modify path so the op is not silently dropped.
            if (op.Op.TableDiff is { } td)
            {
                var savedAuthor0 = state.AuthorOverride;
                var savedSource0 = state.RightSource;
                var savedId0 = state.RightSourceId;
                state.AuthorOverride = null;
                state.RightSource = baseIr;
                state.RightSourceId = -1;
                RenderModifyBlock(op.Op, state, sink);
                state.AuthorOverride = savedAuthor0;
                state.RightSource = savedSource0;
                state.RightSourceId = savedId0;
            }
            return;
        }

        // Base row + cell source lookups (cell anchors are NOT in AnchorIndex, so map from the base table IR).
        var baseRowsByAnchor = IndexRows(baseTblBlock);
        var baseCellsByAnchor = IndexBaseCells(baseTblBlock);

        // The table's properties and grid lead. Its other non-row children (a content control that holds no row, a
        // bookmark) go back before the same base row, as a composed row's go back between its cells (issue #1812).
        var newTbl = new XElement(W.tbl);
        foreach (var property in baseTbl.Elements().Where(e => e.Name == W.tblPr || e.Name == W.tblGrid))
            newTbl.Add(StripUnids(new XElement(property)));
        var extras = op.ControlPlacement?.Children;
        int extrasPlaced = 0;
        void PlaceExtrasBefore(int row)
        {
            while (extras is not null && extrasPlaced < extras.Count && extras[extrasPlaced].Before <= row)
            {
                var child = baseTblBlock.ChildOrder!.Children[extras[extrasPlaced++].Child];
                newTbl.Add(StripUnids(new XElement(child.Source.Element!)));
            }
        }

        // B2: the table-level shells (tblPr/tblGrid) were base-cloned above; swap in the composed winner's and
        // stamp native w:tblPrChange/w:tblGridChange (inner = base) so a table-shell edit round-trips.
        ApplyComposedTableShell(newTbl, baseTbl, op.TableShell, reviewerIrs, state);

        for (int i = 0; i < authoredRows.Count; i++)
        {
            var rowOp = authoredRows[i];
            PlaceExtrasBefore(i);
            switch (rowOp.Kind)
            {
                case IrRowOpKind.EqualRow:
                {
                    if (rowOp.BaseRowAnchor is { } ra && baseRowsByAnchor.TryGetValue(ra, out var src))
                    {
                        // A content-Equal row may still carry a composed trPr/tblPrEx shell edit (B2): build it
                        // and stamp the row-level marker; otherwise it is the base row verbatim.
                        var newRow = StripUnids(new XElement(src));
                        ApplyComposedRowShell(newRow, src, rowOp, reviewerIrs, state);
                        if (rowOp.EqualReviewerMarkers is { } markers)
                        {
                            var counterparts = new List<(int Reviewer, XElement Counterpart)>();
                            foreach (var marker in markers)
                                if (FindRowSource(reviewerIrs[marker.Reviewer], marker.Anchor) is { } counterpart)
                                    counterparts.Add((marker.Reviewer, counterpart));
                            ReconcileCompositeEqualContainerMarkers(newRow, src, counterparts,
                                IrCompositeMarkupRenderer.AuthorsByReviewer(markers, reviewerIrs.Count), state);
                        }
                        newTbl.Add(newRow);
                    }
                    break;
                }
                case IrRowOpKind.InsertRow:
                {
                    // A reviewer-inserted whole row: source it from that reviewer's table at the merged
                    // op's matching InsertRow right anchor.
                    EmitComposedInsertOrDeleteRow(op, rowOp, reviewerIrs, baseIr, state, newTbl, RevKind.Ins);
                    break;
                }
                case IrRowOpKind.DeleteRow:
                {
                    EmitComposedInsertOrDeleteRow(op, rowOp, reviewerIrs, baseIr, state, newTbl, RevKind.Del);
                    break;
                }
                case IrRowOpKind.ModifyRow:
                {
                    EmitComposedModifyRow(rowOp, baseRowsByAnchor, baseCellsByAnchor, baseIr, reviewerIrs,
                        state, newTbl, renderOneCompositeBlock);
                    break;
                }
            }
        }
        PlaceExtrasBefore(int.MaxValue);

        ReconcileComposedTableMarkers(newTbl, op, baseTblBlock, baseRowsByAnchor, baseCellsByAnchor, reviewerIrs, state);

        // The rows and cells were built bare; their content controls go back around them last, once the markers among
        // them are placed (issue #1810). The merger composed the table only because this layout exists.
        if (op.ControlPlacement is { } placement)
        {
            if (placement.Cells.Count > 0)
            {
                var outputRows = newTbl.Elements(W.tr).ToList();
                for (int i = 0; i < authoredRows.Count; i++)
                    if (authoredRows[i].BaseRowAnchor is { } anchor && placement.Cells.TryGetValue(anchor, out var cell))
                        RewrapInControls(outputRows[i], W.tc,
                            BindControlLayout(cell.Layout, baseTblBlock.Rows[cell.Row].ChildOrder, null), state);
            }
            if (placement.Rows is not null)
            {
                var orders = placement.TableAnchors.ToDictionary(t => t.Key,
                    t => ((IrTable)reviewerIrs[t.Key].AnchorIndex[t.Value]).ChildOrder);
                var tableControls = BindControlLayout(placement.Rows,
                    id => (id.Left ? baseTblBlock.ChildOrder : orders[id.Source])!.Children[id.Entry].Source.Element!);
                RewrapInControls(newTbl, W.tr, tableControls, state);
            }
        }
        sink.Add(newTbl);
    }

    /// <summary>Emit a composed whole-row insert/delete: resolve the row's source <c>w:tr</c> (a reviewer's
    /// inserted row from the merged TableDiff's matching InsertRow right anchor, or the base row for a delete)
    /// under the relocating reviewer's state, whole-mark it, and append it.</summary>
    private static void EmitComposedInsertOrDeleteRow(
        IrCompositeOp op, IrAuthoredRowOp rowOp, IReadOnlyList<IrDocument> reviewerIrs, IrDocument baseIr,
        RenderState state, XElement newTbl, RevKind kind)
    {
        var savedAuthor = state.AuthorOverride;
        var savedSource = state.RightSource;
        var savedId = state.RightSourceId;
        try
        {
            if (kind == RevKind.Del)
            {
                // Delete: source the base row by its base anchor.
                if (rowOp.BaseRowAnchor is { } ra)
                {
                    var baseTbl = ResolveBlock(op.Op.LeftAnchor, baseIr) as IrTable;
                    var src = baseTbl?.Rows.FirstOrDefault(r => r.Anchor.ToString() == ra)?.Source.Element;
                    if (src != null)
                    {
                        var row = StripUnids(new XElement(src));
                        state.AuthorOverride = rowOp.Author;
                        state.RightSourceId = rowOp.SourceReviewer;
                        MarkWholeRow(row, RevKind.Del, state);
                        newTbl.Add(row);
                    }
                }
                return;
            }

            // Insert: source the reviewer's inserted row directly by its right anchor (carried on the authored
            // row op).
            int reviewer = rowOp.SourceReviewer;
            if (reviewer < 0 || reviewer >= reviewerIrs.Count || rowOp.RightRowAnchor is not { } rra)
                return;
            var reviewerIr = reviewerIrs[reviewer];
            var rowSrc = FindRowSource(reviewerIr, rra);
            if (rowSrc == null)
                return;
            var newRow = StripUnids(new XElement(rowSrc));
            state.AuthorOverride = rowOp.Author;
            state.RightSource = reviewerIr;
            state.RightSourceId = reviewer;
            state.RegisterMediaReferences(newRow);
            MarkWholeRow(newRow, RevKind.Ins, state);
            newTbl.Add(newRow);
        }
        finally
        {
            state.AuthorOverride = savedAuthor;
            state.RightSource = savedSource;
            state.RightSourceId = savedId;
        }
    }

    /// <summary>The source <c>w:tr</c> a row anchor resolves to in <paramref name="ir"/>, or null.</summary>
    private static XElement? FindRowSource(IrDocument ir, string rowAnchor) =>
        IrCompositeMerger.RowIndex(ir).GetValueOrDefault(rowAnchor)?.Source.Element;

    /// <summary>The source <c>w:tc</c> a cell anchor resolves to in <paramref name="ir"/> (cells are not in
    /// AnchorIndex): walk every indexed table's rows/cells, recursing into nested tables. Null if unknown.</summary>
    private static XElement? FindCellSource(IrDocument ir, string cellAnchor)
    {
        foreach (var block in ir.AnchorIndex.Values)
            if (block is IrTable tbl && FindCellSourceInTable(tbl, cellAnchor) is { } found)
                return found;
        return null;
    }

    private static XElement? FindCellSourceInTable(IrTable tbl, string cellAnchor)
    {
        foreach (var row in tbl.Rows)
            foreach (var cell in row.Cells)
            {
                if (cell.Anchor.ToString() == cellAnchor)
                    return cell.Source.Element;
                foreach (var b in cell.Blocks)
                    if (b is IrTable nested && FindCellSourceInTable(nested, cellAnchor) is { } found)
                        return found;
            }
        return null;
    }

    /// <summary>Emit a composed ModifyRow: a new <c>w:tr</c> from the BASE row's trPr + per-cell content (base
    /// passthrough or per-cell-block composite render).</summary>
    private static void EmitComposedModifyRow(
        IrAuthoredRowOp rowOp,
        Dictionary<string, XElement> baseRowsByAnchor,
        Dictionary<string, XElement> baseCellsByAnchor,
        IrDocument baseIr, IReadOnlyList<IrDocument> reviewerIrs, RenderState state, XElement newTbl,
        Action<IrCompositeOp, IrDocument, IReadOnlyList<IrDocument>, RenderState, List<XElement>> renderOneCompositeBlock)
    {
        if (rowOp.BaseRowAnchor is not { } rowAnchor || !baseRowsByAnchor.TryGetValue(rowAnchor, out var baseRowSrc))
            return;

        // Properties lead; the base row's other non-cell children (a row-level bookmark, say) go back between
        // the same base cells, as in the two-way RenderModifyRow (issue #864).
        var baseShell = SplitRowShell(baseRowSrc);
        var baseCellOrdinal = RowCells(baseRowSrc).Select((cell, index) => (cell, index))
            .ToDictionary(pair => pair.cell, pair => pair.index);
        var newRow = new XElement(W.tr);
        foreach (var pre in baseShell.Properties)
            newRow.Add(StripUnids(new XElement(pre)));
        int markersPlaced = 0;
        void PlaceBaseMarkersBefore(int baseCellIndex)
        {
            for (; markersPlaced < baseShell.Markers.Count && baseShell.Markers[markersPlaced].CellsBefore <= baseCellIndex; markersPlaced++)
                newRow.Add(StripUnids(new XElement(baseShell.Markers[markersPlaced].Element)));
        }

        // B2: swap in the composed winner's trPr/tblPrEx and stamp the row-level marker (inner = base), so a
        // row-shell edit that rides alongside cell edits round-trips.
        ApplyComposedRowShell(newRow, baseRowSrc, rowOp, reviewerIrs, state);

        if (rowOp.ComposedCells is not { } cells)
        {
            // No per-cell view: keep the base row verbatim (defensive).
            newTbl.Add(StripUnids(new XElement(baseRowSrc)));
            return;
        }

        foreach (var cellOp in cells)
        {
            // A reviewer-INSERTED cell (column add): the whole cell clones from the reviewer, marked
            // w:tcPr/w:cellIns + ins-marked content — accept keeps it, reject removes it.
            if (cellOp.Kind == IrAuthoredCellKind.InsertCell)
            {
                EmitComposedInsertedCell(cellOp, reviewerIrs, state, newRow);
                continue;
            }

            XElement? baseCellSrc = cellOp.BaseCellAnchor != null
                && baseCellsByAnchor.TryGetValue(cellOp.BaseCellAnchor, out var bc) ? bc : null;
            if (baseCellSrc == null)
                continue;
            if (baseCellOrdinal.TryGetValue(baseCellSrc, out var baseCellIndex))
                PlaceBaseMarkersBefore(baseCellIndex);

            // A reviewer-DELETED base cell (column remove): the base cell marked w:tcPr/w:cellDel +
            // del-marked content — accept removes it, reject restores it.
            if (cellOp.Kind == IrAuthoredCellKind.DeleteCell)
            {
                var deletedCell = StripUnids(new XElement(baseCellSrc));
                var savedAuthor0 = state.AuthorOverride;
                state.AuthorOverride = cellOp.Author;
                MarkWholeCell(deletedCell, RevKind.Del, state);
                state.AuthorOverride = savedAuthor0;
                newRow.Add(deletedCell);
                continue;
            }

            // The cell SHELL (tcPr etc.) is cloned from the base cell by default; when the merger attributed
            // the shell to a reviewer (ShellSourceReviewer/ShellRightCellAnchor — a changed cell, so a
            // width/merge-only edit composes instead of silently reverting to the base shell), clone that
            // reviewer's right-cell shell instead. Falls back to base if the reviewer cell is unresolvable.
            var shellSrc = baseCellSrc;
            if (cellOp.ShellSourceReviewer >= 0 && cellOp.ShellSourceReviewer < reviewerIrs.Count
                && cellOp.ShellRightCellAnchor is { } shellAnchor
                && FindCellSource(reviewerIrs[cellOp.ShellSourceReviewer], shellAnchor) is { } reviewerCellSrc)
            {
                shellSrc = reviewerCellSrc;
            }

            // The shell's properties first; the base cell's bookmarks and comment ranges between blocks stay in
            // place among its blocks (issue #1149).
            var newCell = new XElement(W.tc);
            foreach (var pre in shellSrc.Elements().Where(e => !IsBlockContent(e) && !IsBlockLevelMarker(e)))
                newCell.Add(StripUnids(new XElement(pre)));

            // The winner's shell was swapped in above; stamp a native w:tcPrChange (inner = BASE tcPr)
            // attributed to the shell winner, so accept keeps the winner's shell and reject restores the base
            // shell BYTES (not just the text). No-op when the reviewer shell is canonically equal to base
            // (ShellDiffers short-circuits) or when the base shell was kept (shellSrc == baseCellSrc). B2.
            if (!ReferenceEquals(shellSrc, baseCellSrc) && state.Settings.TrackTableFormatChanges)
            {
                var savedShellAuthor = state.AuthorOverride;
                state.AuthorOverride = cellOp.ShellAuthor;
                ApplyShellChange(newCell, W.tcPr, W.tcPrChange, baseCellSrc.Element(W.tcPr), state,
                    idOnly: false, TcPrInnerExclude);
                state.AuthorOverride = savedShellAuthor;
            }

            // Each reviewer's comparison of this cell places that reviewer's markers between its blocks, as the
            // reviewers' body comparisons do for the body (issue #1175).
            var cellAuthors = new string[reviewerIrs.Count];
            foreach (var rc in cellOp.ReviewerCells ?? IrNodeList.Empty<IrReviewerCell>())
                if (rc.Reviewer >= 0 && rc.Reviewer < cellAuthors.Length)
                    cellAuthors[rc.Reviewer] = rc.Author;
            if (cellOp.ComposedBlockOps is { } blockOps)
            {
                var reviewerCellOps = cellOp.ReviewerCells is { } reviewerCells
                    ? Enumerable.Range(0, reviewerIrs.Count).Select(r => (IReadOnlyList<IrEditOp>)
                        (reviewerCells.FirstOrDefault(c => c.Reviewer == r)?.BlockOps ?? IrNodeList.Empty<IrEditOp>())).ToList()
                    : null;
                var cellMarkers = PlanCompositeBlockLevelMarkers(blockOps, baseIr, reviewerIrs, reviewerCellOps,
                    cellAuthors, state);
                var equalMarkers = cellOp.ReviewerCells is { } markerCells && markerCells.Any(c => c.ContentEqual)
                    ? markerCells.Where(c => c.ContentEqual).SelectMany(c => c.BlockOps.Where(b => b.RightAnchor is not null).Select(b =>
                        (b.LeftAnchor, Marker: new IrEqualReviewerMarkers(c.Reviewer, b.RightAnchor!, c.Author))))
                        .ToLookup(c => c.LeftAnchor, c => c.Marker) : null;
                var cellSink = new List<XElement>();
                state.IndexEditedMoves(blockOps.Select(block => block.Op));
                for (int b = 0; b < blockOps.Count; b++)
                {
                    if (cellMarkers?.Before(b) is { } before)
                        cellSink.AddRange(before);
                    var block = blockOps[b];
                    if (equalMarkers?[block.Op.LeftAnchor].ToList() is { Count: > 0 } markers)
                        block = block with { EqualReviewerMarkers = IrNodeList.From(
                            (block.EqualReviewerMarkers ?? IrNodeList.Empty<IrEqualReviewerMarkers>()).Concat(markers)) };
                    int firstOutput = cellSink.Count;
                    renderOneCompositeBlock(block, baseIr, reviewerIrs, state, cellSink);
                    cellMarkers?.PlaceInside(b, firstOutput, cellSink);
                }
                if (cellMarkers?.Before(blockOps.Count) is { } trailing)
                    cellSink.AddRange(trailing);
                if (!cellSink.Any(IsBlockContent))
                {
                    cellSink.Clear();
                    foreach (var b in baseCellSrc.Elements().Where(e => IsBlockContent(e) || IsBlockLevelMarker(e)))
                        cellSink.Add(StripUnids(new XElement(b)));
                }
                newCell.Add(cellSink);
            }
            else
            {
                // Base passthrough: the base cell's content verbatim, with the markers of each reviewer who left
                // the content equal but not the markers.
                foreach (var b in baseCellSrc.Elements().Where(e => IsBlockContent(e) || IsBlockLevelMarker(e)))
                    newCell.Add(StripUnids(new XElement(b)));
                var counterparts = (cellOp.ReviewerCells ?? IrNodeList.Empty<IrReviewerCell>())
                    .Where(c => c.ContentEqual && c.Reviewer >= 0 && c.Reviewer < reviewerIrs.Count)
                    .Select(c => (c.Reviewer, Cell: FindCellSource(reviewerIrs[c.Reviewer], c.RightCellAnchor)))
                    .Where(c => c.Cell is not null).Select(c => (c.Reviewer, c.Cell!)).ToList();
                if (counterparts.Count > 0)
                    ReconcileCompositeEqualContainerMarkers(newCell, baseCellSrc, counterparts, cellAuthors, state);
            }
            newRow.Add(newCell);
        }

        // No whole-row media registration here (unlike the two-way RenderModifyRow): each reviewer-sourced
        // cell-block already registered its own media clones under the CORRECT per-cell RightSourceId inside
        // RenderOneCompositeBlock, and base-passthrough cells reference base parts already present in the
        // output package (the assembly clones the base package). A whole-row catch-all would (a) double-register
        // those reviewer clones and (b) bucket them under whatever RightSourceId is left over after the per-cell
        // restore (typically base/-1 or an unrelated reviewer), so a cell image could be skipped or imported from
        // the WRONG reviewer's package on an r:id collision.
        PlaceBaseMarkersBefore(int.MaxValue);
        newTbl.Add(newRow);
    }

    /// <summary>Map each base cell's anchor to its source <c>w:tc</c> (cells are not in AnchorIndex).</summary>
    private static Dictionary<string, XElement> IndexBaseCells(IrTable table)
    {
        var map = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var row in table.Rows)
            foreach (var cell in row.Cells)
            {
                var src = cell.Source.Element;
                if (src != null)
                    map[cell.Anchor.ToString()] = src;
            }
        return map;
    }

    /// <summary>Index a table's rows by their anchor string for source-row lookup during table rendering.</summary>
    internal static Dictionary<string, XElement> IndexRows(IrTable? table)
    {
        var map = new Dictionary<string, XElement>(StringComparer.Ordinal);
        if (table == null)
            return map;
        foreach (var row in table.Rows)
        {
            var src = row.Source.Element;
            if (src != null)
                map[row.Anchor.ToString()] = src;
        }
        return map;
    }

    /// <summary>
    /// The elements that follow <paramref name="start"/> in document order: its descendants, then each
    /// following sibling's subtree at every level up to the root. Equivalent to the root's
    /// <c>Descendants()</c> after <paramref name="start"/>, without walking everything before it.
    /// </summary>
    internal static IEnumerable<XElement> ElementsAfterInDocumentOrder(XElement start)
    {
        foreach (var d in start.Descendants())
            yield return d;
        for (var level = start; level != null; level = level.Parent)
        {
            foreach (var sibling in level.ElementsAfterSelf())
            {
                yield return sibling;
                foreach (var d in sibling.Descendants())
                    yield return d;
            }
        }
    }

    /// <summary>
    /// Safety net for relocations (issue #887): a move range this render generated whose <c>w:name</c> has no
    /// range of the other direction anywhere in the body is lowered to plain <c>w:del</c>/<c>w:ins</c>, and its
    /// range markers are dropped. A move range an input carries (kept by <c>PreserveInputRevisions</c>) is the
    /// input's own and is never touched. Word pairs move ranges by name, so a lone half would read as a move to nowhere. The pairer only
    /// pairs content both surfaces draw finely, but a renderer fallback the pairer cannot foresee (a table
    /// row whose cells cannot be paired, say) can still draw one half whole. Accept and reject are unaffected:
    /// a moved-from run deletes like a deletion and a moved-to run inserts like an insertion.
    /// </summary>
    internal static void LowerUnpairedMoveRanges(List<XElement> blocks, IReadOnlySet<string> generatedNames)
    {
        var starts = blocks.SelectMany(b => b.DescendantsAndSelf())
            .Where(e => e.Name == W.moveFromRangeStart || e.Name == W.moveToRangeStart)
            .ToList();
        if (starts.Count == 0)
            return;
        var fromNames = starts.Where(e => e.Name == W.moveFromRangeStart)
            .Select(e => (string?)e.Attribute(W.name)).ToHashSet(StringComparer.Ordinal);
        var toNames = starts.Where(e => e.Name == W.moveToRangeStart)
            .Select(e => (string?)e.Attribute(W.name)).ToHashSet(StringComparer.Ordinal);
        foreach (var start in starts)
        {
            bool isFrom = start.Name == W.moveFromRangeStart;
            var name = (string?)start.Attribute(W.name);
            if (name is null || !generatedNames.Contains(name) || (isFrom ? toNames : fromNames).Contains(name))
                continue;
            var id = (string?)start.Attribute(W.id);
            var endName = isFrom ? W.moveFromRangeEnd : W.moveToRangeEnd;
            var wrapperName = isFrom ? W.moveFrom : W.moveTo;
            XElement? end = null;
            var wrappers = new List<XElement>();
            foreach (var e in ElementsAfterInDocumentOrder(start))
            {
                if (e.Name == endName && (string?)e.Attribute(W.id) == id)
                {
                    end = e;
                    break;
                }
                if (e.Name == wrapperName)
                    wrappers.Add(e);
            }
            foreach (var wrapper in wrappers)
                if (isFrom) LowerMoveSource(wrapper);
                else wrapper.Name = W.ins;
            start.Remove();
            end?.Remove();
        }
    }

    private static void SimplifyMoveMarkup(List<XElement> blocks)
    {
        // A preserved range may end between blocks, where the marker has no parent to remove it from.
        blocks.RemoveAll(b => b.Name == W.moveFromRangeEnd || b.Name == W.moveToRangeEnd);
        foreach (var block in blocks)
            SimplifyMoveMarkup(block);
    }

    /// <summary>In-place rewrite of native move markup under one block to plain del/ins (mirrors
    /// <c>WmlComparer</c>'s <c>SimplifyMoveMarkupToDelIns</c>): <c>w:moveFrom</c> → <c>w:del</c>,
    /// <c>w:moveTo</c> → <c>w:ins</c>, and all four range markers removed.</summary>
    internal static void SimplifyMoveMarkup(XElement block)
    {
        foreach (var moveFrom in block.DescendantsAndSelf(W.moveFrom).ToList())
            LowerMoveSource(moveFrom);
        foreach (var moveTo in block.DescendantsAndSelf(W.moveTo).ToList())
            moveTo.Name = W.ins;
        block.DescendantsAndSelf()
            .Where(e => e.Name == W.moveFromRangeStart || e.Name == W.moveFromRangeEnd ||
                        e.Name == W.moveToRangeStart || e.Name == W.moveToRangeEnd)
            .Remove();
    }

    /// <summary>Lower a move source to a deletion, preserving nested revisions and textbox text.</summary>
    private static void LowerMoveSource(XElement moveFrom)
    {
        RevisionOps.SpellTextAsDeleted(moveFrom);
        moveFrom.Name = W.del;
    }

    // ----------------------------------------------------------------- note-scope markup

    /// <summary>
    /// Apply note-scope edit ops inside the footnotes/endnotes parts of the output package. For each
    /// <see cref="IrNoteDiff"/>, locate the matching <c>w:footnote</c>/<c>w:endnote</c> (by <c>@w:id</c>) in the
    /// LEFT-based part, render its block ops (reusing <see cref="RenderBlockOp"/> — note anchors resolve in the
    /// shared AnchorIndex), and replace the note's block-level children with the rendered blocks. Notes the diff
    /// did not touch are left untouched. A note id present in the diff but absent in the part is skipped (the
    /// body still round-trips).
    /// </summary>
    private static void RenderNoteScopes(
        IReadOnlyList<IrNoteDiff> noteOps, RenderState state, MainDocumentPart main,
        WordprocessingDocument? wDocRight, IrDiffSettings settings,
        OpenXmlMemoryStreamDocument leftStreamDoc, OpenXmlMemoryStreamDocument rightStreamDoc)
    {
        // Group note diffs by their target part so each part is loaded/saved once.
        var footnoteDiffs = noteOps.Where(n => n.Kind == IrNoteKind.Footnote).ToList();
        var endnoteDiffs = noteOps.Where(n => n.Kind == IrNoteKind.Endnote).ToList();

        var rightMain = wDocRight?.MainDocumentPart;
        ApplyNoteDiffsToPart(footnoteDiffs, EnsureNotePart(main, isFootnote: true, rightMain),
            rightMain?.FootnotesPart, W.footnote, W.footnotes, state, settings, leftStreamDoc, rightStreamDoc);
        ApplyNoteDiffsToPart(endnoteDiffs, EnsureNotePart(main, isFootnote: false, rightMain),
            rightMain?.EndnotesPart, W.endnote, W.endnotes, state, settings, leftStreamDoc, rightStreamDoc);
    }

    /// <summary>Return the output's footnotes/endnotes part, creating an EMPTY one (with the right part's
    /// boilerplate separator/continuation notes copied so references resolve) when the LEFT package lacks it
    /// but the diff inserts notes into that scope. Returns null only if there is genuinely no such scope.</summary>
    private static OpenXmlPart? EnsureNotePart(MainDocumentPart main, bool isFootnote, MainDocumentPart? rightMain)
    {
        var existing = isFootnote ? (OpenXmlPart?)main.FootnotesPart : main.EndnotesPart;
        if (existing != null)
            return existing;
        // No part on the left. If the right side has none either, nothing to render.
        var rightPart = isFootnote ? (OpenXmlPart?)rightMain?.FootnotesPart : rightMain?.EndnotesPart;
        if (rightPart == null)
            return null;

        // Seed only boilerplate: inserted content notes must start from an empty LEFT baseline so reject
        // removes their content. A normal note's id may be zero; its type determines whether it is boilerplate.
        var newPart = isFootnote
            ? (OpenXmlPart)main.AddDeterministicPart<FootnotesPart>("rIdFootnotes")
            : main.AddDeterministicPart<EndnotesPart>("rIdEndnotes");
        var rootName = isFootnote ? W.footnotes : W.endnotes;
        var noteName = isFootnote ? W.footnote : W.endnote;
        var rightRoot = rightPart.GetXDocument().Root;
        var newRoot = new XElement(rootName,
            rightRoot?.Attributes() ?? Enumerable.Empty<XAttribute>());
        if (rightRoot != null)
            foreach (var note in rightRoot.Elements(noteName)
                         .Where(WmlToMarkdownConverter.IsBoilerplateNote))
                newRoot.Add(new XElement(note));
        var xDoc = newPart.GetXDocument();
        if (xDoc.Root == null)
            xDoc.Add(newRoot);
        else
            xDoc.Root.ReplaceWith(newRoot);
        newPart.PutXDocument();
        return newPart;
    }

    private static void ApplyNoteDiffsToPart(
        List<IrNoteDiff> diffs, OpenXmlPart? part, OpenXmlPart? rightPart, XName noteName, XName rootName,
        RenderState state, IrDiffSettings settings, OpenXmlMemoryStreamDocument leftStreamDoc,
        OpenXmlMemoryStreamDocument rightStreamDoc)
    {
        if (diffs.Count == 0 || part == null)
            return;
        var xDoc = part.GetXDocument();
        var root = xDoc.Root;
        if (root == null)
            return;
        var rightRoot = rightPart?.GetXDocument().Root;

        // The registry is shared by body, notes, and stories. Take a per-note-part watermark so the
        // relationships for clones rendered below are imported from THIS right note part, rather than the
        // main document part (OOXML relationship ids are part-scoped).
        int clonesBefore = state.RightSourcedClones.Count;
        bool changed = false;
        // Resolve every note by its LEFT id before any is re-id'd below: when an inserted reference shifts the
        // numbering, matched notes move along a chain (1→2, 2→3), and looking up left id 2 after note 1 took
        // id 2 found the wrong note, so two definitions ended up with one note's text.
        var leftNotesById = root.Elements(noteName)
            .Where(e => e.Attribute(W.id) != null && !WmlToMarkdownConverter.IsBoilerplateNote(e))
            .GroupBy(e => (string)e.Attribute(W.id)!)
            .ToDictionary(g => g.Key, g => g.First());
        foreach (var diff in diffs)
        {
            // M2.5 Task 3: the output part is seeded from the LEFT document, so a MATCHED note is located by its
            // LEFT id (which may differ from the right/scope id under reference-order correspondence). A
            // wholly-inserted note has no LeftNoteId and is built from the right note's shell.
            var noteEl = diff.LeftNoteId is { } lid ? leftNotesById.GetValueOrDefault(lid) : null;
            if (noteEl == null)
            {
                // The note is absent in the LEFT part (a wholly-inserted note). Create its wrapper by cloning
                // the RIGHT note element's shell (attributes + non-block prelude) so the inserted blocks land in
                // a schema-valid w:footnote/w:endnote; the ops (all InsertBlock) supply the content.
                var rightNote = rightRoot?.Elements(noteName)
                    .FirstOrDefault(e => (string?)e.Attribute(W.id) == diff.NoteId
                        && !WmlToMarkdownConverter.IsBoilerplateNote(e));
                if (rightNote == null)
                    continue;
                noteEl = new XElement(noteName, rightNote.Attributes());
                foreach (var pre in rightNote.Elements().Where(e => !IsBlockContent(e) && !IsBlockLevelMarker(e)))
                    noteEl.Add(StripUnids(new XElement(pre)));
                root.Add(noteEl);
            }

            // Render the note's block ops to a fresh block list (same dispatch as the body).
            var noteBlocks = new List<XElement>();
            RenderBlockOpsWordShaped(diff.Ops, state, noteBlocks);
            if (state.LeftPreservedOriginals is not null)
                PairMoveRanges(noteBlocks);
            if (settings is { RenderMoves: true, SimplifyMoveMarkup: true })
                SimplifyMoveMarkup(noteBlocks);

            // Strip engine-internal pt bookkeeping from the rendered blocks.
            foreach (var b in noteBlocks)
                StripUnids(b);

            // Replace the note's block-level children (w:p / w:tbl / w:sdt), keeping any non-block prelude.
            // The note's bookmarks and comment ranges between blocks ride with the rendered blocks (issue #1149).
            noteEl.Elements().Where(e => IsBlockContent(e) || IsBlockLevelMarker(e) || PreservedRangeStarts.ContainsKey(e.Name)).Remove();
            noteEl.Add(noteBlocks);

            // Re-id a MATCHED note's definition to its RIGHT/scope id so the definition shares an id space with
            // the body's ins/equal references (which clone from the RIGHT and carry the right id). The output part
            // was seeded from the LEFT, so a matched note still carries its LEFT id here — left and right id spaces
            // diverge whenever an inserted note shifts the numbering (WC034-After3: matched left-en#1 → right-en#2).
            // Without this, the equal body reference (right id) and its definition (left id) disagree and the
            // RenumberNoteIds pass below cannot link them. Del-only notes (no diff, left content only) keep their
            // LEFT id and are reconciled by the renumber pass via their del reference. A new id CAN equal another
            // note's left id (a chain of shifted ids), which is why notes are resolved up front.
            if (diff.LeftNoteId != null && diff.NoteId != diff.LeftNoteId)
                noteEl.SetAttributeValue(W.id, diff.NoteId);
            changed = true;
        }

        if (changed)
        {
            ImportNoteSourcedRelationships(state, clonesBefore, part, rightPart,
                leftStreamDoc, rightStreamDoc);

            // A note part should never carry pt bookkeeping in the output.
            foreach (var attr in root.DescendantsAndSelf().Attributes()
                         .Where(a => a.Name.Namespace == PtOpenXml.pt).ToList())
                attr.Remove();
            part.PutXDocument();
        }
    }

    /// <summary>
    /// Import media parts plus hyperlink/external relationships referenced by clones registered while one
    /// footnote/endnote part was rendered. The body import cannot serve these clones: relationship ids are
    /// scoped to the note part that owns them.
    /// </summary>
    private static void ImportNoteSourcedRelationships(
        RenderState state, int clonesBefore, OpenXmlPart outputPart, OpenXmlPart? rightPart,
        OpenXmlMemoryStreamDocument leftStreamDoc, OpenXmlMemoryStreamDocument rightStreamDoc)
    {
        ImportRightSourcedMedia(state.RightSourcedClones.Skip(clonesBefore).ToList(),
            outputPart, rightPart, leftStreamDoc, rightStreamDoc);
    }

    // ----------------------------------------------------------------- header/footer story markup (2026-07-03)

    /// <summary>
    /// Apply header/footer story edit ops inside the output package's header/footer parts. A MATCHED
    /// story (both part URIs set) locates the LEFT part by URI — the output is a left-package clone, so
    /// left URIs resolve directly — renders its ops through the shared <see cref="RenderBlockOp"/>
    /// dispatch (story anchors resolve in the shared AnchorIndex; revision ids draw from the same
    /// <see cref="RenderState"/> counter as the body, staying document-unique), and replaces the part
    /// root's block-level children. Right-sourced clones inside a story import their media/hyperlink
    /// relationships into THAT part (header/footer parts own their relationships — the main-part import
    /// cannot resolve them).
    /// </summary>
    private static void RenderHeaderFooterScopes(
        IReadOnlyList<IrHeaderFooterDiff> hfOps, RenderState state, MainDocumentPart main,
        MainDocumentPart? rightMain, IrDiffSettings settings,
        OpenXmlMemoryStreamDocument leftStreamDoc, OpenXmlMemoryStreamDocument rightStreamDoc)
    {
        // A left story can feed several independently revised output stories. Materialize every clone BEFORE
        // rendering any primary story: otherwise a primary A→B rewrite would become the accidental source for a
        // later A→C clone and rejecting that clone would restore B rather than the real left A.
        var outputParts = new Dictionary<int, OpenXmlPart>();
        for (int index = 0; index < hfOps.Count; index++)
        {
            var diff = hfOps[index];
            if (!diff.CloneLeftPart || diff.LeftPartUri is not { } leftUri)
                continue;
            var sourcePart = FindHeaderFooterPart(main, diff.IsHeader, leftUri);
            var clone = sourcePart is null
                ? null
                : CloneHeaderFooterPart(sourcePart, diff.IsHeader, main, leftStreamDoc);
            if (clone is not null)
                outputParts[index] = clone;
        }

        for (int index = 0; index < hfOps.Count; index++)
        {
            var diff = hfOps[index];
            if (diff.LeftPartUri is { } leftUri)
            {
                // Matched (rebuild with token-level markup) or deleted-only (all content marked w:del —
                // the part and its reference stay; accept leaves an empty story, Word's own behavior).
                OpenXmlPart? part = diff.CloneLeftPart
                    ? outputParts.TryGetValue(index, out var clonedPart) ? clonedPart : null
                    : FindHeaderFooterPart(main, diff.IsHeader, leftUri);
                if (part is null)
                    continue; // left part vanished (malformed input) — keep the carry-over
                outputParts[index] = part;
                if (diff.RightPartUri is { } rightUri)
                    state.StoryOutputParts[rightUri] = part;
                // A topology-only record rebinds an inherited reference without changing the story's content.
                if (diff.Ops.Count > 0)
                {
                    ApplyHeaderFooterDiffToPart(diff, part, state, settings, rightMain, leftStreamDoc, rightStreamDoc);
                    state.RenderedStoryParts.Add(part);
                }
                if (diff.ReferenceBindings is not { Count: > 0 })
                    EnsureStoryReference(diff, part, main);
            }
            else
            {
                var part = InsertHeaderFooterStory(
                    diff, state, main, rightMain, settings, leftStreamDoc, rightStreamDoc);
                if (part is not null)
                {
                    outputParts[index] = part;
                    state.RenderedStoryParts.Add(part);
                }
            }
        }

        ApplyHeaderFooterReferenceBindings(hfOps, outputParts, main, rightMain, state);
        // The references above change only the main part's tree. Saved once here: saving it for each
        // reference writes the whole document out once per header and footer.
        main.PutXDocument();
    }

    /// <summary>
    /// Create a fresh header/footer part from a pristine LEFT story root before any redline rendering. The
    /// rebuilt story may contain deleted or moved LEFT content, so its original rIds must remain valid in the
    /// clone; connect the clone to the existing left-package targets under the SAME local relationship ids.
    /// RIGHT-sourced content receives fresh, isolated relationship ids during the normal story import below.
    /// </summary>
    private static OpenXmlPart? CloneHeaderFooterPart(
        OpenXmlPart sourcePart, bool isHeader, MainDocumentPart main,
        OpenXmlMemoryStreamDocument leftStreamDoc)
    {
        var sourceRoot = sourcePart.GetXDocument().Root;
        if (sourceRoot is null)
            return null;

        OpenXmlPart clonePart = isHeader
            ? main.AddDeterministicPart<HeaderPart>("rIdHeader")
            : main.AddDeterministicPart<FooterPart>("rIdFooter");
        var cloneRoot = new XElement(sourceRoot);
        var cloneXDoc = clonePart.GetXDocument();
        if (cloneXDoc.Root is null)
            cloneXDoc.Add(cloneRoot);
        else
            cloneXDoc.Root.ReplaceWith(cloneRoot);

        var sourcePackagePart = leftStreamDoc.GetPackage().GetPart(sourcePart.Uri);
        var clonePackagePart = leftStreamDoc.GetPackage().GetPart(clonePart.Uri);
        CopyStoryRelationshipsWithOriginalIds(sourcePackagePart, clonePackagePart);
        clonePart.PutXDocument();
        return clonePart;
    }

    /// <summary>
    /// Give a cloned story the LEFT source's relationship graph without changing its rIds. Header/footer parts
    /// live in the same package as their source, so their existing targets can be shared safely; the renderer
    /// never mutates those targets. This deliberately differs from cross-document imports, which must create
    /// isolated parts and rewrite only RIGHT-sourced XML.
    /// </summary>
    private static void CopyStoryRelationshipsWithOriginalIds(PackagePart sourcePart, PackagePart destinationPart)
    {
        foreach (var relationship in sourcePart.GetRelationships())
        {
            if (destinationPart.RelationshipExists(relationship.Id))
                continue;

            Uri targetUri = relationship.TargetUri;
            if (relationship.TargetMode == TargetMode.Internal)
            {
                try
                {
                    targetUri = PackUriHelper.ResolvePartUri(sourcePart.Uri, relationship.TargetUri);
                }
                catch (ArgumentException)
                {
                    // Preserve a malformed/dangling target verbatim. It was already present on the left source,
                    // and retaining its local rId is safer than silently rebinding it to an unrelated target.
                }
            }

            destinationPart.CreateRelationship(
                targetUri, relationship.TargetMode, relationship.RelationshipType, relationship.Id);
        }
    }

    /// <summary>
    /// Render a RIGHT-only (inserted) story: create a fresh header/footer part seeded from the right
    /// part's root shell, render the all-insert ops into it, attach a <c>w:headerReference</c>/
    /// <c>w:footerReference</c> (typed by the story's kind) to the output body's sectPr at the story's
    /// section ordinal, and ensure the visibility flag the story needs — <c>w:titlePg</c> on that sectPr
    /// for a First story, <c>w:evenAndOddHeaders</c> in the settings part for an Even story (ensured,
    /// not revision-tracked — sectPr/settings changes are outside w:sectPrChange scope in v1). Accept
    /// keeps the inserted content; reject strips it, leaving an EMPTY story — text-level ≡ the left's
    /// absent story, matching Word's own reject behavior for an inserted header.
    /// </summary>
    private static OpenXmlPart? InsertHeaderFooterStory(
        IrHeaderFooterDiff diff, RenderState state, MainDocumentPart main, MainDocumentPart? rightMain,
        IrDiffSettings settings, OpenXmlMemoryStreamDocument leftStreamDoc,
        OpenXmlMemoryStreamDocument rightStreamDoc)
    {
        if (rightMain is null || diff.RightPartUri is null)
            return null;
        var rightPart = FindHeaderFooterPart(rightMain, diff.IsHeader, diff.RightPartUri);
        var rightRoot = rightPart?.GetXDocument().Root;
        if (rightRoot is null)
            return null;

        // Locate the target sectPr FIRST — a story that cannot attach must not create an orphan part.
        // Document-order sectPr enumeration matches the reader's section ordinals. A section ordinal the
        // output body cannot represent (the section structure itself changed) is skipped: the revisions
        // surface still reports the story, the markup omission is a documented v1 ceiling.
        var mainXDoc = main.GetXDocument();
        var body = mainXDoc.Root?.Element(W.body);
        if (body is null)
            return null;
        // A w:sectPrChange's inner sectPr is change history, not a section — counting it mis-indexes
        // multi-section outputs.
        var sectPrs = BlockMetadataOps.SectionBreaks(body).ToList();
        if (diff.SectionIndex >= sectPrs.Count)
            return null;

        OpenXmlPart newPart = diff.IsHeader
            ? main.AddDeterministicPart<HeaderPart>("rIdHeader")
            : main.AddDeterministicPart<FooterPart>("rIdFooter");
        state.StoryOutputParts[diff.RightPartUri] = newPart;
        var newRoot = new XElement(rightRoot.Name, rightRoot.Attributes());
        var xDoc = newPart.GetXDocument();
        if (xDoc.Root == null)
            xDoc.Add(newRoot);
        else
            xDoc.Root.ReplaceWith(newRoot);

        int clonesBefore = state.RightSourcedClones.Count;
        var blocks = new List<XElement>();
        RenderBlockOpsWordShaped(diff.Ops, state, blocks);
        if (settings is { RenderMoves: true, SimplifyMoveMarkup: true })
            SimplifyMoveMarkup(blocks);
        newRoot.Add(blocks);

        ImportStorySourcedRelationships(diff, state, clonesBefore, newPart, rightMain,
            leftStreamDoc, rightStreamDoc);

        foreach (var attr in newRoot.DescendantsAndSelf().Attributes()
                     .Where(a => a.Name.Namespace == PtOpenXml.pt).ToList())
            attr.Remove();
        newPart.PutXDocument();

        if (diff.ReferenceBindings is not { Count: > 0 })
        {
            // Legacy/single-cell shape: attach directly. Refined topology records attach all cells together
            // after every output part exists, so a clone can safely rejoin the original at a later section.
            BindHeaderFooterReference(diff.IsHeader, diff.Kind, diff.SectionIndex, newPart, main, rightMain, state);
        }
        return newPart;
    }

    /// <summary>Whether the right document's <paramref name="sectionIndex"/>-th section activates
    /// <c>w:titlePg</c> (sectPrChange inners excluded from the section count).</summary>
    private static bool? RightSectionTitlePg(MainDocumentPart rightMain, int sectionIndex)
    {
        var body = rightMain.GetXDocument().Root?.Element(W.body);
        if (body is null)
            return null;
        var sectPrs = BlockMetadataOps.SectionBreaks(body).ToList();
        return sectionIndex >= 0 && sectionIndex < sectPrs.Count
            ? WordprocessingMLUtil.GetBoolProp(sectPrs[sectionIndex], W.titlePg) : null;
    }

    /// <summary>
    /// Apply the static refined topology emitted by the builder. References themselves have no native revision
    /// representation, so each binding deliberately changes the output's section map while the bound story part
    /// contains the normal reversible content redline. A binding replaces an explicit same-kind ref when present
    /// (rather than appending a duplicate) and is otherwise inserted in schema order.
    /// </summary>
    private static void ApplyHeaderFooterReferenceBindings(
        IReadOnlyList<IrHeaderFooterDiff> hfOps, IReadOnlyDictionary<int, OpenXmlPart> outputParts,
        MainDocumentPart main, MainDocumentPart? rightMain, RenderState state)
    {
        for (int index = 0; index < hfOps.Count; index++)
        {
            var diff = hfOps[index];
            if (diff.ReferenceBindings is not { Count: > 0 } bindings ||
                !outputParts.TryGetValue(index, out var part))
                continue;
            foreach (var binding in bindings)
                BindHeaderFooterReference(diff.IsHeader, binding.Kind, binding.SectionIndex, part, main, rightMain,
                    state, binding.RightSectionIndex);
        }
    }

    private static void BindHeaderFooterReference(
        bool isHeader, IrHeaderFooterKind kind, int sectionIndex, OpenXmlPart part,
        MainDocumentPart main, MainDocumentPart? rightMain, RenderState state, int? rightSectionIndex = null)
    {
        var body = main.GetXDocument().Root?.Element(W.body);
        if (body is null)
            return;
        var sectPrs = BlockMetadataOps.SectionBreaks(body).ToList();
        if (sectionIndex < 0 || sectionIndex >= sectPrs.Count)
            return;

        var sectPr = sectPrs[sectionIndex];
        var refName = isHeader ? W.headerReference : W.footerReference;
        string typeValue = kind switch
        {
            IrHeaderFooterKind.First => "first",
            IrHeaderFooterKind.Even => "even",
            _ => "default",
        };
        string relationshipId = main.GetIdOfPart(part);
        // A reference written without w:type, which the schema requires, is read as the default story. It is bound
        // only when the section has no typed reference of the kind, and it is given its type, so a reader that
        // skips an untyped reference still finds the redlined story (issue #1803). Besides the typed duplicates
        // removed as before, only another reference to the same part is a duplicate.
        var sameKind = sectPr.Elements(refName).Where(reference => IrReader.ReferenceKind(reference) == kind).ToList();
        var typed = sameKind.Where(reference => (string?)reference.Attribute(W.type) == typeValue).ToList();
        if (sameKind.Count > 0)
        {
            var bound = typed.Count > 0 ? typed[0] : sameKind[0];
            var previousId = (string?)bound.Attribute(R.id);
            bound.SetAttributeValue(W.type, typeValue);
            bound.SetAttributeValue(R.id, relationshipId);
            foreach (var duplicate in typed.Skip(1).Concat(sameKind.Where(reference => reference != bound &&
                         (string?)reference.Attribute(R.id) is { } id && (id == previousId || id == relationshipId))).Distinct().ToList())
                duplicate.Remove();
        }
        else
        {
            var newReference = new XElement(refName,
                new XAttribute(W.type, typeValue), new XAttribute(R.id, relationshipId));
            // CT_SectPr orders all headers before all footers. Insert a header before the first footer;
            // insert a footer after the final header (or before an existing footer when no headers exist).
            if (isHeader)
            {
                var firstFooter = sectPr.Element(W.footerReference);
                if (firstFooter is null)
                    sectPr.AddFirst(newReference);
                else
                    firstFooter.AddBeforeSelf(newReference);
            }
            else
            {
                var lastHeader = sectPr.Elements(W.headerReference).LastOrDefault();
                if (lastHeader is not null)
                    lastHeader.AddAfterSelf(newReference);
                else if (sectPr.Element(W.footerReference) is { } firstFooter)
                    firstFooter.AddBeforeSelf(newReference);
                else
                    sectPr.AddFirst(newReference);
            }
        }

        // Revised content can precede a deleted carrier whose first-page flag differs in either
        // direction. Use its source section even for unchanged stories; no right owner means leave
        // the original visibility alone. A latent First reference must stay latent.
        bool? sourceTitlePg = rightMain is null ? null : RightSectionTitlePg(rightMain, rightSectionIndex ?? sectionIndex);
        // Older scripts had only an ordinal and activated First stories; they cannot prove
        // ownership for the new two-direction synchronization.
        if (rightSectionIndex is null && (kind != IrHeaderFooterKind.First || sourceTitlePg != true)) sourceTitlePg = null;
        if (sourceTitlePg is { } titlePg &&
            WordprocessingMLUtil.GetBoolProp(sectPr, W.titlePg) != titlePg)
        {
            var before = new XElement(sectPr);
            if (!titlePg) sectPr.Element(W.titlePg)?.Remove();
            else if (sectPr.Element(W.titlePg) is { } flag) flag.Attribute(W.val)?.Remove();
            else InsertIntoSectPr(sectPr, new XElement(W.titlePg));
            // The story binding can activate a deleted carrier before its boundary disappears.
            // Preserve the original flag on rejection, including an explicit false value. An
            // existing property revision already owns the before-image and must remain singular.
            if (state.Settings.TrackSectionFormatChanges && sectPr.Element(W.sectPrChange) is null)
                ApplySectPrChange(sectPr, before, sectPr, state);
        }
        if (rightMain?.DocumentSettingsPart?.GetXDocument().Root?.Element(W.evenAndOddHeaders) is not null &&
            kind == IrHeaderFooterKind.Even)
            WordprocessingMLUtil.EnsureEvenAndOddHeaders(main);
    }

    /// <summary>
    /// A matched or deleted-only story merges into the LEFT part assuming "the part and its
    /// reference stay". When the left reference lived on an inline <c>w:sectPr</c> the body render
    /// did not preserve (the section structure collapsed), the merged part is ORPHANED — nothing
    /// renders and reject cannot restore the left story. Re-attach a reference of the story's
    /// kind/type at its section ordinal (clamped to the surviving structure) iff no reference of
    /// that kind/type is reachable there — a reference on this or any EARLIER section keeps the
    /// story reachable via OOXML inheritance.
    /// </summary>
    private static void EnsureStoryReference(IrHeaderFooterDiff diff, OpenXmlPart part, MainDocumentPart main)
    {
        var body = main.GetXDocument().Root?.Element(W.body);
        if (body is null)
            return;
        var sectPrs = BlockMetadataOps.SectionBreaks(body).ToList();
        if (sectPrs.Count == 0)
            return;
        int idx = Math.Min(diff.SectionIndex, sectPrs.Count - 1);
        var refName = diff.IsHeader ? W.headerReference : W.footerReference;
        string typeValue = diff.Kind switch
        {
            IrHeaderFooterKind.First => "first",
            IrHeaderFooterKind.Even => "even",
            _ => "default",
        };
        if (sectPrs.Take(idx + 1).Any(s =>
                s.Elements(refName).Any(e => IrReader.ReferenceKind(e) == diff.Kind)))
            return;
        sectPrs[idx].AddFirst(new XElement(refName,
            new XAttribute(W.type, typeValue),
            new XAttribute(R.id, main.GetIdOfPart(part))));
    }

    private static void InsertIntoSectPr(XElement sectPr, XElement element) =>
        WordprocessingMLUtil.InsertSectPrChildInOrder(sectPr, element);

    /// <summary>The output package's header (or footer) part with the given URI, or null.</summary>
    private static OpenXmlPart? FindHeaderFooterPart(MainDocumentPart main, bool isHeader, Uri partUri)
    {
        var parts = isHeader ? main.HeaderParts.Cast<OpenXmlPart>() : main.FooterParts.Cast<OpenXmlPart>();
        return parts.FirstOrDefault(p => p.Uri == partUri);
    }

    /// <summary>
    /// Render one story diff's ops into <paramref name="part"/>: same recipe as a note scope — render,
    /// simplify moves, strip pt bookkeeping, replace the root's block-level children (keeping any
    /// non-block prelude) — plus the PER-PART media import: clones registered while rendering THIS
    /// story's ops are right-HEADER-part-sourced, so their relationships import from the right story
    /// part into this output part (not the main part).
    /// </summary>
    private static void ApplyHeaderFooterDiffToPart(
        IrHeaderFooterDiff diff, OpenXmlPart part, RenderState state, IrDiffSettings settings,
        MainDocumentPart? rightMain, OpenXmlMemoryStreamDocument leftStreamDoc,
        OpenXmlMemoryStreamDocument rightStreamDoc)
    {
        var xDoc = part.GetXDocument();
        var root = xDoc.Root;
        if (root is null)
            return;

        // Slice the clone registry around this story's render so ONLY its clones import into this part.
        int clonesBefore = state.RightSourcedClones.Count;
        var blocks = new List<XElement>();
        RenderBlockOpsWordShaped(diff.Ops, state, blocks);
        if (settings is { RenderMoves: true, SimplifyMoveMarkup: true })
            SimplifyMoveMarkup(blocks);

        // The story's bookmarks and comment ranges between blocks ride with the rendered blocks (issue #1149).
        root.Elements().Where(e => IsBlockContent(e) || IsBlockLevelMarker(e)).Remove();
        root.Add(blocks);

        ImportStorySourcedRelationships(diff, state, clonesBefore, part, rightMain,
            leftStreamDoc, rightStreamDoc);

        foreach (var attr in root.DescendantsAndSelf().Attributes()
                     .Where(a => a.Name.Namespace == PtOpenXml.pt).ToList())
            attr.Remove();
        part.PutXDocument();
    }

    /// <summary>
    /// Import media parts + hyperlink/external relationships referenced by the clones registered during
    /// one story's render (<paramref name="clonesBefore"/> marks the registry watermark) from the RIGHT
    /// story part into the output story part. Relationship ids are part-scoped in OOXML, which is why the
    /// body's main-part import cannot serve header/footer content.
    /// </summary>
    private static void ImportStorySourcedRelationships(
        IrHeaderFooterDiff diff, RenderState state, int clonesBefore, OpenXmlPart outputPart,
        MainDocumentPart? rightMain, OpenXmlMemoryStreamDocument leftStreamDoc,
        OpenXmlMemoryStreamDocument rightStreamDoc)
    {
        if (rightMain is null || diff.RightPartUri is null)
            return;
        var storyClones = state.RightSourcedClones.Skip(clonesBefore).ToList();
        if (storyClones.Count == 0)
            return;
        var rightPart = FindHeaderFooterPart(rightMain, diff.IsHeader, diff.RightPartUri);
        if (rightPart is null)
            return;

        ImportHyperlinkAndExternalRelationships(storyClones, outputPart, rightPart);

        var outPkgPart = leftStreamDoc.GetPackage().GetPart(outputPart.Uri);
        var rightPkgPart = rightStreamDoc.GetPackage().GetPart(rightPart.Uri);
        foreach (var clone in storyClones)
            PackageMerge.MoveRelatedPartsToDestination(
                rightPkgPart, outPkgPart, clone, skipDanglingRelationships: true,
                skipHeaderFooterReferences: true);
    }

    // ----------------------------------------------------------------- note-id renumber (M2.6 Task 1)

    /// <summary>LEFT id → RIGHT id of each matched note of <paramref name="kind"/> whose definition
    /// <see cref="ApplyNoteDiffsToPart"/> re-ids to its right id.</summary>
    private static Dictionary<string, string> ReIdMatchedNotes(IReadOnlyList<IrNoteDiff>? noteOps, IrNoteKind kind)
    {
        var map = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var diff in noteOps ?? Array.Empty<IrNoteDiff>())
            if (diff.Kind == kind && diff.LeftNoteId is { } leftId && leftId != diff.NoteId)
                map[leftId] = diff.NoteId;
        return map;
    }

    /// <summary>
    /// Renumber footnote/endnote ids in the produced package to <b>body-reference document order</b>, mirroring
    /// <c>WmlComparer</c>'s <c>ChangeFootnoteEndnoteReferencesToUniqueRange</c>. Walk every body reference
    /// (<paramref name="refName"/>) in document order; the n-th reference (1-based) names note ordinal <c>n</c>.
    /// Each reference's <c>@w:id</c> is rewritten to <c>n</c> and its definition (matched by side: a reference
    /// inside <c>w:del</c> resolves a LEFT-sourced definition, an <c>w:ins</c>/equal reference a RIGHT-sourced one)
    /// is renumbered to <c>n</c> and emitted in that order. Reserved separator/continuation boilerplate notes
    /// (<c>w:type</c> other than <c>normal</c>) keep their ids and lead the part. References without definitions
    /// are removed. Definitions that no surviving reference names are still carried (after the renumbered ones,
    /// original order) so accept/reject — which drop the
    /// opposite side's references — never dangle: each surviving reference still resolves, and the kept ids stay an
    /// ASCENDING subsequence of the renumbered space, so the read-order note sequence matches the right document on
    /// accept and the left on reject. Idempotent when ids already coincide; runs for every render.
    /// <para><b>Nested references.</b> The body walk cannot see a reference living INSIDE a note's definition
    /// body (a note that itself cites a note). Each renumbered definition's old→new id is therefore returned
    /// to the caller, which — after BOTH kinds' passes ran — sweeps BOTH note parts remapping nested
    /// references of BOTH kinds (<see cref="RemapNestedNoteReferences"/>). Same-kind nesting (a footnote
    /// citing a footnote) and CROSS-kind nesting (a footnote citing an endnote, or vice versa) are both
    /// covered: the cross-kind case needs the OTHER kind's remap applied to THIS kind's part, which is why the
    /// sweep runs once over both parts with both maps rather than per-pass.</para>
    /// <para><b>Known limitation (unexercised in the M2.6 corpus; documented per the T1 review).</b>
    /// <i>Deletedness keys on <c>w:delText</c>.</i> <c>IsDeletedOnly</c> classifies a definition as deleted-only
    /// via "has <c>w:delText</c> and no live <c>w:t</c>"; a deleted note whose body carries NO text at all (no
    /// <c>w:delText</c>, no <c>w:t</c>) is therefore filed with the live definitions, where a right note with the
    /// same id can shadow it. No corpus fixture has a textless deleted note.</para>
    /// <para><paramref name="matchedLeftToRightIds"/> maps a matched note's LEFT id to the RIGHT id its definition
    /// was re-id'd to, so a deleted reference (which still carries the left id) finds it (issue #840).</para>
    /// </summary>
    /// <returns>Each renumbered definition's OLD id → NEW id (empty when nothing renumbered), for the caller's
    /// nested-reference sweep across both note parts.</returns>
    internal static Dictionary<string, string> RenumberNoteIds(MainDocumentPart main, XName refName, XName noteName, XName rootName,
        OpenXmlPart? notePart, OpenXmlPart? rightNotePart, IReadOnlyDictionary<string, string>? matchedLeftToRightIds = null)
    {
        var empty = new Dictionary<string, string>(StringComparer.Ordinal);
        // Reference walk in document order. Each reference's revision side selects which definition it names.
        var mainXDoc = main.GetXDocument();
        var bodyRefs = mainXDoc.Root?.Element(W.body)?.Descendants(refName).ToList() ?? new List<XElement>();
        if (bodyRefs.Count == 0)
        {
            // No references — nothing to renumber against; leave the part as-is.
            return empty;
        }

        // A missing part is an empty definition set and goes through the same reference walk.
        var noteRoot = notePart?.GetXDocument().Root;
        var notes = noteRoot?.Elements(noteName) ?? Enumerable.Empty<XElement>();
        var reserved = notes.Where(WmlToMarkdownConverter.IsBoilerplateNote).ToList();
        var realNotes = notes.Where(e => !WmlToMarkdownConverter.IsBoilerplateNote(e)).ToList();

        // Prefer the reference's revision side when left/right definition ids collide. A matched note whose
        // revised text is empty also has only delText, so the other partition is a fallback for the SAME id.
        bool IsDeletedOnly(XElement note)
        {
            bool hasLiveText = note.Descendants(W.t)
                .Any(t => !t.Ancestors().Any(a => a.Name == W.del));
            bool hasDelText = note.Descendants(W.delText).Any();
            return hasDelText && !hasLiveText;
        }
        // A del reference is cloned from the LEFT document, so it carries its note's LEFT id — and a deleted-only
        // definition keeps its LEFT id too. Look it up by that id (issue #840): the former first-come dequeue of
        // deleted-only definitions paired every del reference with the wrong note, and left the last one with no
        // note at all, as soon as one left note was MATCHED to a right note while its own reference was deleted
        // (the matched note is live, so the queue was one short).
        var delById = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var note in realNotes.Where(IsDeletedOnly))
            if ((string?)note.Attribute(W.id) is { } id)
                delById[id] = note;
        var liveById = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var note in realNotes.Where(n => !IsDeletedOnly(n)))
        {
            var id = (string?)note.Attribute(W.id);
            if (id != null) liveById[id] = note;   // last wins; ids are unique among live defs post matched-id fix
        }

        var orderedDefs = new List<XElement>();
        var assignedIdByDef = new Dictionary<XElement, string>();
        // Each renumbered definition's OLD id → NEW id, so a reference to it that the body walk did NOT visit
        // (one nested INSIDE another note's body — a note that cites a note) can be remapped afterwards. Without
        // this the nested ref keeps the old id while its definition moves, dangling on accept/reject. Returned
        // to the caller, which sweeps BOTH note parts once BOTH kinds' remaps exist (cross-kind nesting).
        var idRemap = new Dictionary<string, string>(StringComparer.Ordinal);
        // Real notes renumber to 1..N — but a RESERVED boilerplate note can occupy a POSITIVE id (Word's
        // continuationNotice rides at id 1 in the NVCA contract), and reserved notes keep their ids and lead the
        // part. Starting the real-note counter at 1 would then re-mint id 1 for the first real note, colliding
        // with continuationNotice (a duplicate w:id on EVERY edit, even body/format-only). Start above the
        // highest positive reserved id so the renumbered range is disjoint from the kept boilerplate ids. The
        // {-1,0}-only reserved set (the synthetic corpus, and most docs) yields 1 — unchanged.
        int next = reserved
            .Select(n => int.TryParse((string?)n.Attribute(W.id), out var v) ? v : 0)
            .Where(v => v > 0)
            .DefaultIfEmpty(0)
            .Max() + 1;
        foreach (var r in bodyRefs)
        {
            var oldId = (string?)r.Attribute(W.id);
            if (oldId == null) continue;
            bool isDel = r.Ancestors().Any(a => a.Name == W.del || a.Name == W.moveFrom);
            // ins/equal → the live definition with the reference's (right) id. del → the deleted-only definition
            // with the reference's (left) id (left-sourced, vanishes on accept); but a del reference whose note was
            // NOT deleted — its DEFINITION is preserved (a matched note whose only reference was deleted, so the
            // def lingers unreferenced) — has no deleted-only def, so fall back to the LIVE def carrying the
            // reference's id. Without the fallback the del reference gets a fresh sequential id while its
            // preserved def keeps its original id, and reject dangles (the renumbered reference resolves to no
            // definition) whenever the original id ≠ the reference's ordinal — masked by the {1,2}-in-order
            // corpus, exposed by gapped ids (e.g. the NVCA contract's 111 footnotes).
            // A matched note re-id'd to its RIGHT id (ApplyNoteDiffsToPart) is found under that id, so a del
            // reference to it follows the re-id first.
            XElement? def = !isDel
                ? liveById.GetValueOrDefault(oldId) ?? delById.GetValueOrDefault(oldId)
                : matchedLeftToRightIds is not null && matchedLeftToRightIds.TryGetValue(oldId, out var rightId)
                    ? liveById.GetValueOrDefault(rightId) ?? delById.GetValueOrDefault(rightId)
                    : delById.GetValueOrDefault(oldId) ?? liveById.GetValueOrDefault(oldId);

            // An unresolved reference cannot receive an id, including when the notes part is absent.
            if (def == null)
            {
                r.Remove();
                continue;
            }

            // A note referenced more than once corresponds once: the FIRST reference fixes its id; later references
            // to the same definition reuse it (mirroring the builder's first-reference-wins correspondence).
            if (assignedIdByDef.TryGetValue(def, out var existing))
            {
                r.SetAttributeValue(W.id, existing);
                continue;
            }

            var newId = next.ToString();
            r.SetAttributeValue(W.id, newId);
            next++;
            var defOldId = (string?)def.Attribute(W.id);
            def.SetAttributeValue(W.id, newId);
            if (defOldId != null && defOldId != newId) idRemap[defOldId] = newId;
            assignedIdByDef[def] = newId;
            orderedDefs.Add(def);
        }

        // Carry any real definitions no surviving reference named (orphaned/unreferenced notes), after the
        // renumbered ones, preserving their relative order and, where it is still free, their existing id. A
        // deleted note can be left unreferenced while its id is reused: the body pairs references by position,
        // the notes pair by content, so when the original's second note matches the revised first note the
        // original's first note is deleted but both body references stay equal and name the renumbered live
        // notes. Its old id then names another definition, so it takes a fresh one (issue #840).
        var usedIds = new HashSet<string>(
            reserved.Concat(assignedIdByDef.Keys).Select(n => (string?)n.Attribute(W.id)).OfType<string>(),
            StringComparer.Ordinal);
        foreach (var note in realNotes)
        {
            if (assignedIdByDef.ContainsKey(note))
                continue;
            if ((string?)note.Attribute(W.id) is not { } id || !usedIds.Add(id))
            {
                while (usedIds.Contains(next.ToString()))
                    next++;
                var fresh = next.ToString();
                next++;
                note.SetAttributeValue(W.id, fresh);
                usedIds.Add(fresh);
            }
            orderedDefs.Add(note);
        }

        // Rewrite the part: reserved boilerplate first, then notes in body-reference order.
        noteRoot?.Elements(noteName).Remove();
        noteRoot?.Add(reserved.Concat(orderedDefs));

        main.PutXDocument();
        notePart?.PutXDocument();

        // NESTED references (same-kind AND cross-kind) are remapped by the caller's
        // RemapNestedNoteReferences sweep, which runs after BOTH kinds' renumber passes so a footnote-nested
        // endnote reference sees the endnote remap and vice versa.
        return idRemap;
    }

    /// <summary>
    /// Remap NESTED note references — references living inside another note's definition body, which the
    /// body-order renumber walk never visits — across BOTH note parts, for BOTH kinds. A footnote body can
    /// nest a footnote reference (same-kind) or an endnote reference (CROSS-kind), and vice versa; each nested
    /// reference whose definition was renumbered must follow it or it dangles on accept/reject. Runs once,
    /// after both <see cref="RenumberNoteIds"/> passes, with both kinds' old→new maps — a per-pass sweep
    /// cannot fix cross-kind nesting because the other kind's remap does not exist yet.
    /// </summary>
    internal static void RemapNestedNoteReferences(MainDocumentPart main,
        Dictionary<string, string> footnoteRemap, Dictionary<string, string> endnoteRemap)
    {
        if (footnoteRemap.Count == 0 && endnoteRemap.Count == 0)
            return;
        foreach (var part in new OpenXmlPart?[] { main.FootnotesPart, main.EndnotesPart })
        {
            var root = part?.GetXDocument().Root;
            if (root == null)
                continue;
            bool changed = false;
            foreach (var nestedRef in root.Descendants()
                         .Where(e => e.Name == W.footnoteReference || e.Name == W.endnoteReference))
            {
                var remap = nestedRef.Name == W.footnoteReference ? footnoteRemap : endnoteRemap;
                var id = (string?)nestedRef.Attribute(W.id);
                if (id != null && remap.TryGetValue(id, out var mapped))
                {
                    nestedRef.SetAttributeValue(W.id, mapped);
                    changed = true;
                }
            }
            if (changed)
                part!.PutXDocument();
        }
    }

    // ----------------------------------------------------------------- comment normalization

    private static readonly XNamespace W14ns = "http://schemas.microsoft.com/office/word/2010/wordml";
    private static readonly XNamespace W15ns = "http://schemas.microsoft.com/office/word/2012/wordml";
    private static readonly XNamespace W16cidNs = "http://schemas.microsoft.com/office/word/2016/wordml/cid";

    /// <summary>The set of comment ids ANCHORED in a source IR document's body — scanned from each block's
    /// provenance source element for <c>w:commentRangeStart</c>/<c>w:commentReference</c> ids (the comment
    /// analogue of <see cref="BodyBookmarkNames"/>). Used to classify a rendered comment as common (in both
    /// sources) / right-added / left-deleted for round-trip-correct normalization.</summary>
    internal static HashSet<string> BodyCommentIds(IrDocument? source) =>
        CommentIdsIn(source?.Body.Blocks ?? Enumerable.Empty<IrBlock>());

    /// <summary>The comment ids anchored in a source document's headers and footers (see
    /// <see cref="BodyCommentIds"/>).</summary>
    private static HashSet<string> StoryCommentIds(IrDocument? source) =>
        CommentIdsIn(source is null ? Enumerable.Empty<IrBlock>()
            : source.Headers.Concat(source.Footers).SelectMany(story => story.Scope.Blocks));

    private static HashSet<string> CommentIdsIn(IEnumerable<IrBlock> blocks)
    {
        var ids = new HashSet<string>();
        foreach (var block in blocks)
        {
            var el = block.Source.Element;
            if (el == null)
                continue;
            foreach (var m in el.DescendantsAndSelf()
                         .Where(e => e.Name == W.commentRangeStart || e.Name == W.commentReference))
                if ((string?)m.Attribute(W.id) is { Length: > 0 } i)
                    ids.Add(i);
        }
        return ids;
    }

    /// <summary>
    /// Merge RIGHT-only comment definitions (+ their <c>commentsExtended</c> reply links and
    /// <c>commentsIds</c> durable ids) into the output's LEFT-based comments part. The fine path emits
    /// right-sourced content (equal/insert spans, EqualBlock) verbatim, so a comment ADDED in the right document
    /// has its markers in the body but its <c>w:comment</c> definition only in the RIGHT package — it would
    /// dangle. Copy each referenced-but-undefined right comment in (creating the comments part if the left had
    /// none), then carry its threading metadata so a right-added reply still links to its parent. No-op when the
    /// right has no comments part or every referenced comment already resolves.
    /// </summary>
    internal static void MergeRightCommentDefinitions(
        MainDocumentPart main,
        MainDocumentPart? rightMain,
        OpenXmlMemoryStreamDocument outputStream,
        OpenXmlMemoryStreamDocument rightStream,
        IEnumerable<XElement>? stories = null)
    {
        var rightComments = rightMain?.WordprocessingCommentsPart;
        var rightRoot = rightComments?.GetXDocument().Root;
        if (rightRoot == null)
            return;
        var body = main.GetXDocument().Root?.Element(W.body);
        if (body == null)
            return;

        // The body, and any header or footer story rebuilt from right-sourced content (issue #1174).
        var referenced = body.Descendants().Concat(stories?.SelectMany(s => s.Descendants()) ?? Enumerable.Empty<XElement>())
            .Where(e => e.Name == W.commentRangeStart || e.Name == W.commentRangeEnd || e.Name == W.commentReference)
            .Select(e => (string?)e.Attribute(W.id)).Where(id => id != null).ToHashSet();

        var have = main.WordprocessingCommentsPart?.GetXDocument().Root?.Elements(W.comment)
            .Select(c => (string?)c.Attribute(W.id)).Where(id => id != null).ToHashSet() ?? new HashSet<string?>();
        var toAdd = referenced.Where(id => !have.Contains(id))
            .Select(id => rightRoot.Elements(W.comment).FirstOrDefault(c => (string?)c.Attribute(W.id) == id))
            .Where(def => def != null).Select(def => def!).ToList();
        if (toAdd.Count == 0)
            return;

        var outRoot = EnsureCommentsRoot(main);
        var outputComments = main.WordprocessingCommentsPart!;
        var addedDefinitions = new List<XElement>(toAdd.Count);
        var addedParaIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // The paraIds the output's comments are already keyed on — their definitions' and the threading
        // entries'. A right-added definition reusing one (it numbered a different comment in the other
        // package) takes a fresh package-wide id, and its threading entries follow it below, so it never
        // shares a key with a left comment (issue #1170).
        var commentKeys = new HashSet<string>(
            outRoot.Descendants().Attributes(W14ns + "paraId").Select(a => a.Value)
                .Concat(Internal.CommentOps.ThreadingParaIds(main)),
            StringComparer.OrdinalIgnoreCase);
        var renamedParaIds = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var def in toAdd)
        {
            // Keep the live clone: relationship import rewrites its r:embed/r:id attributes in place.
            // Comment definitions live in comments.xml, not document.xml, so the ordinary body media import
            // cannot repair these references after the XML has been copied into the left-based package.
            var clone = new XElement(def);
            outRoot.Add(clone);
            addedDefinitions.Add(clone);
        }
        // Every clone is in the part before any paraId is minted, so the allocator sees the ones still to come
        // and cannot hand a renamed clone a later clone's paraId (issue #1312).
        Internal.CommentOps.ParaIdAllocator? paraIds = null;
        foreach (var pid in addedDefinitions.SelectMany(clone => clone.Descendants().Attributes(W14ns + "paraId")))
        {
            if (pid.Value.Length == 0)
                continue;
            addedParaIds.Add(pid.Value);
            if (commentKeys.Add(pid.Value))
                continue;
            var fresh = (paraIds ??= new Internal.CommentOps.ParaIdAllocator(main)).Next();
            renamedParaIds[pid.Value] = fresh;
            commentKeys.Add(fresh);
            pid.Value = fresh;
        }

        // Import relationships against their OWNERS: both r:embed media and w:hyperlink r:ids in a
        // comment resolve from comments.xml. The left comments part may already own the same rId for a
        // different image/target, so the shared import routines remap the live clone to a fresh output id.
        ImportHyperlinkAndExternalRelationships(addedDefinitions, outputComments, rightComments!);
        var outputPackagePart = outputStream.GetPackage().GetPart(outputComments.Uri);
        var rightPackagePart = rightStream.GetPackage().GetPart(rightComments!.Uri);
        foreach (var clone in addedDefinitions)
            PackageMerge.MoveRelatedPartsToDestination(
                rightPackagePart, outputPackagePart, clone, skipDanglingRelationships: true,
                skipHeaderFooterReferences: true);

        LinkRepliesToOriginalParents(main, rightMain!, outRoot, addedDefinitions, addedParaIds, renamedParaIds);
        main.WordprocessingCommentsPart!.PutXDocument();

        // Carry threading metadata for the merged comments (paraId-keyed), so a right-added reply keeps its link.
        if (addedParaIds.Count > 0)
        {
            // Guard the commentsExtended merge on the right actually HAVING that part (mirrors the commentsIds
            // guard below). Otherwise the eager `?? AddNewPart<…>()` creates an empty /word/commentsExtended.xml on
            // the LEFT-derived output, and MergeRightThreadingEntries early-returns on the null rightRoot BEFORE
            // seeding it — leaving a rootless part (Sch_MissingPartRootElement) for the common case of a
            // non-threaded right-added comment whose definition paragraph carries a w14:paraId.
            if (rightMain!.WordprocessingCommentsExPart != null)
                MergeRightThreadingEntries(
                    main.WordprocessingCommentsExPart
                        ?? main.AddDeterministicPart<WordprocessingCommentsExPart>("rIdCommentsEx"),
                    rightMain.WordprocessingCommentsExPart,
                    W15ns + "commentsEx", W15ns + "commentEx", W15ns + "paraId", addedParaIds, renamedParaIds,
                    $"<w15:commentsEx xmlns:w=\"{W.w.NamespaceName}\" xmlns:w15=\"{W15ns.NamespaceName}\"/>");
            if (rightMain.WordprocessingCommentsIdsPart != null)
                MergeRightThreadingEntries(
                    main.WordprocessingCommentsIdsPart
                        ?? main.AddDeterministicPart<WordprocessingCommentsIdsPart>("rIdCommentsIds"),
                    rightMain.WordprocessingCommentsIdsPart,
                    W16cidNs + "commentsIds", W16cidNs + "commentId", W16cidNs + "paraId", addedParaIds, renamedParaIds,
                    $"<w16cid:commentsIds xmlns:w=\"{W.w.NamespaceName}\" xmlns:w16cid=\"{W16cidNs.NamespaceName}\"/>");
        }
    }

    /// <summary>
    /// A right-added reply names its parent by the parent's <c>w14:paraId</c> in the RIGHT package, but a parent
    /// the output already holds is the LEFT's definition, which may carry no paraId (a tool that writes none) or
    /// a different one (an editor that renumbers paraIds on save) — so the reply's link would name nothing, or
    /// another comment (issue #1312). <see cref="Internal.CommentOps.AlignIds"/> has already given matching
    /// comments one <c>w:id</c>, so follow the parent through it: the right comment holding that paraId, then
    /// the output definition with the same id, whose last paragraph's paraId (minted when absent) the reply's
    /// link is renamed to. Only the link is translated: the parent's own threading state is the original's,
    /// since threading is not a tracked change and the output's definitions are the original's
    /// (<see cref="CompleteCommentThreadingEntries"/> gives it an entry). A link the output cannot resolve to
    /// exactly one comment — the parent is absent, or two output comments share its author, date and text, so
    /// the id alignment may have paired them crosswise — is dropped, leaving the reply top-level rather than
    /// under a missing or guessed comment.
    /// </summary>
    private static void LinkRepliesToOriginalParents(MainDocumentPart main, MainDocumentPart rightMain,
        XElement outRoot, List<XElement> addedDefinitions, HashSet<string> addedParaIds,
        Dictionary<string, string> renamedParaIds)
    {
        var rightExRoot = rightMain.WordprocessingCommentsExPart?.GetXDocument().Root;
        var rightCommentsRoot = rightMain.WordprocessingCommentsPart?.GetXDocument().Root;
        if (rightExRoot == null || rightCommentsRoot == null)
            return;
        var parents = rightExRoot.Elements(W15ns + "commentEx")
            .Where(e => (string?)e.Attribute(W15ns + "paraId") is { } own && addedParaIds.Contains(own))
            .Select(e => (string?)e.Attribute(W15ns + "paraIdParent"))
            .OfType<string>()
            .Where(parent => !addedParaIds.Contains(parent))
            .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        Internal.CommentOps.ParaIdAllocator? paraIds = null;
        foreach (var parent in parents)
        {
            var rightParentId = (string?)rightCommentsRoot.Elements(W.comment).FirstOrDefault(c =>
                c.Descendants(W.p).Any(p => string.Equals((string?)p.Attribute(W14ns + "paraId"), parent,
                    StringComparison.OrdinalIgnoreCase)))?.Attribute(W.id);
            var outputParent = rightParentId == null ? null : outRoot.Elements(W.comment).FirstOrDefault(c =>
                (string?)c.Attribute(W.id) == rightParentId && !addedDefinitions.Contains(c));
            var identity = outputParent == null ? null : Internal.CommentOps.Identity(outputParent);
            if (outputParent?.Elements(W.p).LastOrDefault() is not { } lastParagraph
                || outRoot.Elements(W.comment).Count(c => Internal.CommentOps.Identity(c) == identity) > 1)
            {
                // MergeRightThreadingEntries drops a link renamed to "".
                renamedParaIds[parent] = "";
                continue;
            }
            if ((string?)lastParagraph.Attribute(W14ns + "paraId") is not { Length: > 0 } outputParaId)
            {
                // Built after every merged clone is in the comments part, so it cannot mint one of theirs.
                outputParaId = (paraIds ??= new Internal.CommentOps.ParaIdAllocator(main)).Next();
                PartNamespaces.EnsureIgnorablePrefix(outRoot, "w14", W14ns);
                lastParagraph.SetAttributeValue(W14ns + "paraId", outputParaId);
            }
            if (!string.Equals(parent, outputParaId, StringComparison.OrdinalIgnoreCase))
                renamedParaIds[parent] = outputParaId;
        }
    }

    /// <summary>Copy every entry of <paramref name="rightPart"/> whose paraId attribute is in
    /// <paramref name="paraIds"/> into <paramref name="outPart"/> (seeded from <paramref name="seedXml"/> when
    /// empty), under the fresh paraId <paramref name="renamed"/> gave its definition, if any (a
    /// <c>w15:paraIdParent</c> naming a renamed definition follows it too, and one renamed to the empty string is
    /// dropped), skipping paraIds already present and
    /// giving a <c>w16cid:durableId</c> the output already uses a fresh value.
    /// Shared by the <c>commentsExtended</c> + <c>commentsIds</c> threading merges.</summary>
    private static void MergeRightThreadingEntries(OpenXmlPart outPart, OpenXmlPart? rightPart,
        XName rootName, XName entryName, XName paraIdAttr, HashSet<string> paraIds,
        IReadOnlyDictionary<string, string> renamed, string seedXml)
    {
        var rightRoot = rightPart?.GetXDocument().Root;
        if (rightRoot == null)
            return;
        var outRoot = EnsurePartRoot(outPart, seedXml);
        var present = outRoot.Elements(entryName).Select(e => (string?)e.Attribute(paraIdAttr)).ToHashSet();
        var durableIds = outRoot.Elements(entryName).Select(e => (string?)e.Attribute(W16cidNs + "durableId"))
            .Where(d => d != null).Select(d => d!).ToHashSet(StringComparer.OrdinalIgnoreCase);
        bool changed = false;
        foreach (var entry in rightRoot.Elements(entryName))
        {
            if ((string?)entry.Attribute(paraIdAttr) is not { } original || !paraIds.Contains(original))
                continue;
            var key = renamed.TryGetValue(original, out var fresh) ? fresh : original;
            if (!present.Add(key))
                continue;
            var copy = new XElement(entry);
            copy.SetAttributeValue(paraIdAttr, key);
            if ((string?)copy.Attribute(W15ns + "paraIdParent") is { } parent && renamed.TryGetValue(parent, out var freshParent))
                copy.SetAttributeValue(W15ns + "paraIdParent", freshParent.Length == 0 ? null : freshParent);
            // A durable id names one comment across the package too: one the original already uses (the other
            // package numbered a different comment with it) is replaced by a fresh one.
            if ((string?)copy.Attribute(W16cidNs + "durableId") is { } durable && !durableIds.Add(durable))
            {
                var freshDurable = Internal.CommentOps.NextDurableId(outRoot);
                copy.SetAttributeValue(W16cidNs + "durableId", freshDurable);
                durableIds.Add(freshDurable);
            }
            outRoot.Add(copy);
            changed = true;
        }
        if (changed)
            outPart.PutXDocument();
    }

    /// <summary>Get the output comments part's root, creating an empty <c>w:comments</c> part if the left had
    /// none (a right-added comment with no left comments at all).</summary>
    private static XElement EnsureCommentsRoot(MainDocumentPart main)
    {
        var part = main.WordprocessingCommentsPart
            ?? main.AddDeterministicPart<WordprocessingCommentsPart>("rIdComments");
        return EnsurePartRoot(part, $"<w:comments xmlns:w=\"{W.w.NamespaceName}\" xmlns:w14=\"{W14ns.NamespaceName}\"/>");
    }

    /// <summary>Return a part's XDocument root, seeding it from <paramref name="seedXml"/> when the part is
    /// empty (a freshly <c>AddNewPart</c>'d part has an empty stream — <see cref="PtOpenXmlExtensions.GetXDocument"/>
    /// returns a rootless <see cref="XDocument"/>). The seed root is added to the SAME cached XDocument the caller
    /// then mutates + <c>PutXDocument</c>s, so there is no stream/annotation staleness.</summary>
    private static XElement EnsurePartRoot(OpenXmlPart part, string seedXml)
    {
        var xdoc = part.GetXDocument();
        if (xdoc.Root == null)
            xdoc.Add(XElement.Parse(seedXml));
        return xdoc.Root!;
    }

    /// <summary>
    /// Reconcile the rendered body's comment markers so every <c>w:commentReference</c> resolves to exactly one
    /// <c>w:comment</c>, every <c>w:commentRangeStart</c> id is unique and pairs 1:1 with a
    /// <c>w:commentRangeEnd</c> of the same id, and an unchanged comment survives BOTH accept and reject. The
    /// comment analogue of <see cref="NormalizeBookmarks"/>; three phases:
    /// <list type="bullet">
    /// <item><b>(A) collapse.</b> A comment present in BOTH sources (common) that still has a marker surviving
    /// both views (<see cref="CommentMarkerView"/> is null: no <c>w:ins</c>/<c>w:del</c> around it and no whole
    /// deleted/inserted block wrapper copy around it) is position-stable (it anchors equal content): collapse each
    /// of its three marker kinds to a single bare survivor (lifting one out of a <c>w:ins</c>/<c>w:del</c> wrapper
    /// if needed) so it survives accept AND reject. The fine path can emit the SAME marker both bare (from the
    /// right model's equal span) and revision-wrapped (from the left model's del span) at an edit boundary — this
    /// de-duplicates that.</item>
    /// <item><b>(B) dedup.</b> A comment whose markers all toggle with a revision, some with the deleted view and
    /// some with the inserted one (a wholly rewritten anchor, a comment in a whole-block-bailed table/opaque, or
    /// one between the blocks of a block wrapper replaced whole — issue #1157), has no survivor of both views:
    /// give the DELETED copy a fresh id + a cloned definition whose <c>w14:paraId</c>s are freshly minted package-wide,
    /// so neither threading nor any body, header, footer or note paragraph shares one (issue #1170).
    /// Accept ≡ right comment, reject ≡ left comment.</item>
    /// <item><b>(C) pair + resolve.</b> Drop any marker/reference whose id has no definition; re-close an
    /// orphaned start with a synthetic zero-width end in the start's own context; drop an orphaned end.</item>
    /// </list>
    /// The blessed <c>WmlComparer</c> oracle drops ALL comments on any edit; this preserves them with
    /// fine per-word markup.
    /// </summary>
    internal static void NormalizeComments(MainDocumentPart main, HashSet<string> leftIds, HashSet<string> rightIds,
        RenderState state, IReadOnlyDictionary<string, string>? addedAuthors = null) =>
        NormalizeComments(main, main, main.GetXDocument().Root?.Element(W.body), leftIds, rightIds, state, addedAuthors);

    /// <summary>The same passes over one story: the body, or a header or footer part's root (issue #1174). The
    /// story's own <paramref name="storyPart"/> is saved when they change it; the comments part is shared.</summary>
    private static void NormalizeComments(MainDocumentPart main, OpenXmlPart storyPart, XElement? body,
        HashSet<string> leftIds, HashSet<string> rightIds, RenderState state,
        IReadOnlyDictionary<string, string>? addedAuthors = null)
    {
        if (body == null)
            return;
        var commentsPart = main.WordprocessingCommentsPart;

        static string? IdOf(XElement e) => (string?)e.Attribute(W.id);
        static bool InBothViews(XElement e) => CommentMarkerView(e) == null;
        List<XElement> Markers() => body.Descendants()
            .Where(e => (e.Name == W.commentRangeStart || e.Name == W.commentRangeEnd || e.Name == W.commentReference)
                        && IsRunLevelCommentMarker(e)).ToList();

        bool changed = false;

        // An invalid source may repeat a reference inside one replaced wrapper. It is still one
        // comment in that copy, not another reviewer's copy for the clustering pass below (#1197).
        var markers = Markers();
        foreach (var group in markers.Where(m => m.Name == W.commentReference)
            .GroupBy(m => (Id: IdOf(m), Copy: ReplacedWrapperCopy(m)))
            .Where(g => g.Key.Id != null && g.Key.Copy != null))
        {
            foreach (var duplicate in group.Skip(1))
            {
                RemoveCommentMarker(duplicate);
                changed = true;
            }
        }

        // One body scan, grouped by id in document order, serves (A) and (A2) instead of a rescan per id.
        // Both passes only remove, re-parent or wrap their own id's markers, never change an id, and add a
        // marker only as a twin of one (A)'s straddling split has already finished with; so each group stays
        // in document order and needs only its detached members dropped (`StillInBody`) to serve the passes.
        var markersById = markers.Where(m => IdOf(m) != null && StillInBody(m)).GroupBy(m => IdOf(m)!)
            .ToDictionary(g => g.Key, g => g.ToList(), StringComparer.Ordinal);
        List<XElement> MarkersWithId(string id) => markersById[id].Where(StillInBody).ToList();
        bool StillInBody(XElement m) => m.Ancestors().Any(a => ReferenceEquals(a, body));

        // (A) Identity-aware collapse — common comment with a bare survivor → single bare marker per kind.
        var collapsed = new HashSet<string>(StringComparer.Ordinal);
        foreach (var id in markersById.Keys)
        {
            if (!(leftIds.Contains(id) && rightIds.Contains(id)))
                continue; // right-added / left-deleted: keep its revision context
            var all = MarkersWithId(id);
            bool keepBlockCopies = false;
            if (SplitAcrossCommentCopies(all, state) ||
                SplitAroundBlockLevelCopies(all, state, ref changed, out keepBlockCopies))
            {
                changed = true; // every marker is one-sided now → (B) gives each copy its own comment
                continue;
            }
            all = MarkersWithId(id);
            if (!all.Any(InBothViews))
                continue; // every marker toggles with a revision (rewritten anchor, replaced wrapper) → (B)
            collapsed.Add(id);
            XElement? rangeEnd = null, reference = null;
            foreach (var kind in new[] { W.commentRangeStart, W.commentRangeEnd, W.commentReference })
            {
                // A view's own whole copy between blocks stays that view's (issues #1174, #1175).
                var kinds = all.Where(m => m.Name == kind && !(keepBlockCopies && IsBlockLevelRevisionMarker(m))).ToList();
                if (kinds.Count == 0) continue;
                var survivor = CollapseToSurvivor(kinds);
                changed |= survivor.Changed;
                if (kind == W.commentRangeEnd) rangeEnd = survivor.Survivor;
                if (kind == W.commentReference) reference = survivor.Survivor;
            }
            if (rangeEnd is not null && reference?.Parent is { } run && run.Name == W.r &&
                rangeEnd.Ancestors(W.p).FirstOrDefault() is { } paragraph && reference.Ancestors(W.p).FirstOrDefault() == paragraph &&
                XNode.CompareDocumentOrder(reference, rangeEnd) < 0 && InBothViews(reference) && InBothViews(rangeEnd))
            {
                // A shared range surrounds the inserted and deleted copies of the edited word.
                // Its reference follows both copies. A reference run may contain other run content.
                var referenceRun = IsolateReferenceRun(reference, state);
                referenceRun.Remove();
                rangeEnd.AddAfterSelf(referenceRun);
                changed = true;
            }
        }

        // (A2) A comment present in only ONE source is added/deleted by the edit. A BARE marker (it landed in
        //      equal content) would survive BOTH accept and reject — leaking a right-added comment into reject,
        //      or keeping a left-deleted comment on accept. Wrap each bare marker in the matching revision
        //      element so it toggles with its side: right-added → w:ins (reject drops it); left-deleted → w:del
        //      (accept drops it). Markers already in their revision context are left alone.
        foreach (var id in markersById.Keys)
        {
            bool rightAdded = rightIds.Contains(id) && !leftIds.Contains(id);
            bool leftDeleted = leftIds.Contains(id) && !rightIds.Contains(id);
            if (!rightAdded && !leftDeleted)
                continue;
            var kind = rightAdded ? RevKind.Ins : RevKind.Del;
            var savedAuthor = state.AuthorOverride;
            if (rightAdded && addedAuthors?.TryGetValue(id, out var author) == true)
                state.AuthorOverride = author;
            foreach (var m in MarkersWithId(id).Where(InBothViews).ToList())
            {
                WrapMarkerInRevision(m, kind, state);
                changed = true;
            }
            state.AuthorOverride = savedAuthor;
        }

        // (B) A comment whose markers all toggle with a revision but sit in more than one copy of it (the deleted
        //     and the inserted view; in a consolidate, each reviewer's inserted copy too) keeps its id on the first
        //     inserted copy and gives every other copy a fresh id + a cloned definition.
        var commentsRoot = commentsPart?.GetXDocument().Root;
        if (commentsRoot != null)
        {
            var definitions = commentsRoot.Elements(W.comment)
                .Where(c => (string?)c.Attribute(W.id) != null)
                .GroupBy(c => (string)c.Attribute(W.id)!)
                .ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
            // Every marker is renamed at most once: the groups are fixed before any id changes.
            var split = Markers().Where(m => IdOf(m) is { } i && !collapsed.Contains(i) && definitions.ContainsKey(i))
                .GroupBy(m => IdOf(m)!)
                .Select(g => (Id: g.Key, Copies: CommentViewCopies(g.ToList())))
                .Where(c => c.Copies.Count > 1)
                .ToList();
            if (split.Count > 0)
            {
                // Above every comment id in the package — definitions AND markers, so a fresh id never joins an
                // undefined comment's markers still in the body.
                int nextId = Internal.CommentOps.NextCommentId(main);
                // A paraId is unique across the whole package (body, headers, footers, notes, comments and the
                // threading parts), so the clones draw from the package-wide allocator (issue #1170).
                var paraIds = new Internal.CommentOps.ParaIdAllocator(main);
                // One paraId map per round of clones (the k-th extra copy of each comment), so a cloned reply's
                // threading entry can point at its parent's clone from the same round.
                var rounds = new List<Dictionary<string, string>>();
                foreach (var (oldId, copies) in split)
                {
                    int keeper = Math.Max(0, copies.FindIndex(c => c.View == RevKind.Ins));
                    int round = 0;
                    for (int k = 0; k < copies.Count; k++)
                    {
                        if (k == keeper)
                            continue;
                        var newId = (nextId++).ToString(System.Globalization.CultureInfo.InvariantCulture);
                        foreach (var m in copies[k].Markers)
                            m.SetAttributeValue(W.id, newId);
                        var copy = new XElement(definitions[oldId]);
                        copy.SetAttributeValue(W.id, newId);
                        if (rounds.Count == round)
                            rounds.Add(new Dictionary<string, string>(StringComparer.Ordinal));
                        // Give the clone its OWN w14:paraId(s) so it never duplicates a threading key; its
                        // threading entries are cloned below, once every clone's fresh paraId is known.
                        foreach (var pAttr in copy.Descendants().Attributes(W14ns + "paraId").ToList())
                        {
                            var freshPara = paraIds.Next();
                            rounds[round][(string)pAttr] = freshPara;
                            pAttr.Value = freshPara;
                        }
                        commentsRoot.Add(copy);
                        round++;
                    }
                }
                foreach (var freshParaIds in rounds)
                    CloneThreadingEntries(main, freshParaIds);
                commentsPart!.PutXDocument();
                changed = true;
            }
        }

        // (C) Pair + resolve. Drop unresolvable markers, then guarantee 1:1 start↔end pairing.
        var defIds = commentsPart?.GetXDocument().Root?.Elements(W.comment)
            .Select(c => (string?)c.Attribute(W.id)).Where(i => i != null).ToHashSet() ?? new HashSet<string?>();
        foreach (var m in Markers().Where(m => !defIds.Contains(IdOf(m))).ToList())
        {
            RemoveCommentMarker(m);
            changed = true;
        }
        var liveMarkers = Markers();
        var startsById = liveMarkers.Where(m => m.Name == W.commentRangeStart)
            .GroupBy(m => IdOf(m) ?? "").ToDictionary(g => g.Key, g => g.ToList());
        var endsById = liveMarkers.Where(m => m.Name == W.commentRangeEnd)
            .GroupBy(m => IdOf(m) ?? "").ToDictionary(g => g.Key, g => g.ToList());
        foreach (var (id, sl) in startsById)
        {
            int have = endsById.TryGetValue(id, out var el) ? el.Count : 0;
            for (int k = have; k < sl.Count; k++)
            {
                sl[k].AddAfterSelf(new XElement(W.commentRangeEnd, new XAttribute(W.id, id)));
                changed = true;
            }
        }
        foreach (var (id, el) in endsById)
        {
            int have = startsById.TryGetValue(id, out var sl) ? sl.Count : 0;
            for (int k = have; k < el.Count; k++)
            {
                RemoveCommentMarker(el[k]);
                changed = true;
            }
        }

        if (changed)
            storyPart.PutXDocument();
    }

    /// <summary>
    /// Give every comment definition keyed by a <c>w14:paraId</c> its own entry in each comment threading part the
    /// output has: a <c>commentsExtended</c> entry stating the implied state of a comment that had none (open,
    /// top-level), and a <c>commentsIds</c> entry with a fresh durable id. The output mixes comments from two
    /// packages, either of which may lack a part the other brings, so without this a part could cover only the
    /// comments one side keyed (issue #1312). A definition with no paraId cannot be keyed and is left alone.
    /// </summary>
    internal static void CompleteCommentThreadingEntries(MainDocumentPart main)
    {
        var paraIds = main.WordprocessingCommentsPart?.GetXDocument().Root?.Elements(W.comment)
            .Select(c => (string?)c.Elements(W.p).LastOrDefault()?.Attribute(W14ns + "paraId"))
            .OfType<string>().Where(v => v.Length > 0).ToList();
        if (paraIds == null || paraIds.Count == 0)
            return;
        void Complete(OpenXmlPart? part, XName entryName, XName keyName, Func<XElement, string, XElement> entry)
        {
            if (part?.GetXDocument().Root is not { } root)
                return;
            var keyed = root.Elements(entryName).Select(e => (string?)e.Attribute(keyName)).OfType<string>()
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            var missing = paraIds.Where(keyed.Add).ToList();
            foreach (var paraId in missing)
                root.Add(entry(root, paraId));
            if (missing.Count > 0)
                part.PutXDocument();
        }
        Complete(main.WordprocessingCommentsExPart, W15ns + "commentEx", W15ns + "paraId",
            (_, paraId) => new XElement(W15ns + "commentEx", new XAttribute(W15ns + "paraId", paraId), new XAttribute(W15ns + "done", "0")));
        Complete(main.WordprocessingCommentsIdsPart, W16cidNs + "commentId", W16cidNs + "paraId",
            (root, paraId) => new XElement(W16cidNs + "commentId", new XAttribute(W16cidNs + "paraId", paraId),
                new XAttribute(W16cidNs + "durableId", Internal.CommentOps.NextDurableId(root))));
    }

    /// <summary>
    /// Remove comment DEFINITIONS referenced by no live marker in any story — the inverse of
    /// <see cref="NormalizeComments"/> step (C), which drops markers with no definition. The output's comments
    /// part is cloned from the LEFT/original document, so a LEFT comment whose annotated content the diff fully
    /// replaced — leaving no <c>commentRangeStart</c>/<c>commentReference</c> anywhere, not even inside a
    /// preserved <c>w:del</c> — leaves its <c>w:comment</c> definition dangling. Word's compare output never
    /// emits such an orphan (verified against Word's compare output). Their <c>commentsExtended</c>/
    /// <c>commentsIds</c> threading entries (keyed by the comment paragraph's <c>w14:paraId</c>) are pruned in
    /// turn so those don't dangle either. Safe for the round trip: a definition is removed only when NO marker
    /// references it, so neither accept nor reject can resurface the reference — the accept ≡ right / reject ≡
    /// left body contract is untouched (only orphaned <c>comments.xml</c> entries are affected).
    /// </summary>
    internal static void PruneOrphanedComments(MainDocumentPart main)
    {
        var commentsPart = main.WordprocessingCommentsPart;
        var commentsRoot = commentsPart?.GetXDocument().Root;
        if (commentsRoot == null)
            return;

        // A comment referenced in ANY story (body + headers + footers) must be kept.
        var referenced = new HashSet<string>();
        void Collect(XElement? root)
        {
            if (root == null)
                return;
            foreach (var m in root.Descendants()
                         .Where(e => e.Name == W.commentRangeStart || e.Name == W.commentReference))
                if ((string?)m.Attribute(W.id) is { Length: > 0 } id)
                    referenced.Add(id);
        }
        Collect(main.GetXDocument().Root);
        foreach (var h in main.HeaderParts)
            Collect(h.GetXDocument().Root);
        foreach (var f in main.FooterParts)
            Collect(f.GetXDocument().Root);

        var orphans = commentsRoot.Elements(W.comment)
            .Where(c => (string?)c.Attribute(W.id) is { Length: > 0 } id && !referenced.Contains(id))
            .ToList();
        if (orphans.Count == 0)
            return;

        // Threading keys (w14:paraId of the comment's paragraphs) so their commentsExtended/commentsIds
        // entries are pruned in turn.
        var orphanParaIds = orphans
            .SelectMany(c => c.Descendants().Attributes(W14ns + "paraId"))
            .Select(a => a.Value).Where(v => v.Length > 0).ToHashSet();

        foreach (var o in orphans)
            o.Remove();
        commentsPart!.PutXDocument();

        if (orphanParaIds.Count == 0)
            return;
        PruneThreadingEntriesByParaId(main.WordprocessingCommentsExPart, W15ns + "commentEx", W15ns + "paraId", orphanParaIds);
        PruneThreadingEntriesByParaId(main.WordprocessingCommentsIdsPart, W16cidNs + "commentId", W16cidNs + "paraId", orphanParaIds);
    }

    private static void PruneThreadingEntriesByParaId(OpenXmlPart? part, XName entryName, XName paraIdAttr,
        HashSet<string> paraIds)
    {
        var root = part?.GetXDocument().Root;
        if (root == null)
            return;
        var gone = root.Elements(entryName)
            .Where(e => (string?)e.Attribute(paraIdAttr) is { } p && paraIds.Contains(p)).ToList();
        if (gone.Count == 0)
            return;
        foreach (var e in gone)
            e.Remove();
        part!.PutXDocument();
    }

    /// <summary>
    /// The copies of one comment that the markers inside whole-replaced wrapper copies form, per view (views in the
    /// order they first occur, copies in document order of their seeds; markers must come in document order). A view holds as many copies as its most repeated marker kind has markers there — two inserted
    /// references mean two reviewers each replaced the wrapper holding it — and markers of copies of DIFFERENT
    /// wrappers in one view (a range opening in one replaced wrapper and closing in another) belong to one copy.
    /// Each occurrence of that most repeated kind seeds a copy; every other marker joins the copy seeded in the
    /// same wrapper copy element, else a copy of its view still lacking its kind — preferring one whose wrapper copy
    /// carries the same revision author, then the first in document order. The author never decides how many
    /// copies there are (two reviewers may share one); it only breaks that tie.
    /// </summary>
    private static List<(RevKind View, List<XElement> Markers)> CopyClusters(IEnumerable<XElement> markers)
    {
        var placed = markers
            .Select(m => (Marker: m, Copy: ReplacedWrapperCopy(m)))
            .Where(p => p.Copy != null)
            .Select(p => (p.Marker, Copy: p.Copy!, View: WholeWrapperCopyView(p.Copy!)!.Value))
            .ToList();
        var clusters = new List<(RevKind View, XElement Seed, List<XElement> Markers)>();
        foreach (var view in placed.Select(p => p.View).Distinct().ToList())
        {
            var inView = placed.Where(p => p.View == view).ToList();
            var seedKind = inView.GroupBy(p => p.Marker.Name).OrderByDescending(g => g.Count())
                .ThenBy(g => KindOrder(g.Key)).First().Key;
            var own = new List<(RevKind View, XElement Seed, List<XElement> Markers)>();
            foreach (var seed in inView.Where(p => p.Marker.Name == seedKind))
                own.Add((view, seed.Copy, new List<XElement> { seed.Marker }));
            foreach (var p in inView.Where(p => p.Marker.Name != seedKind))
            {
                bool Lacks((RevKind View, XElement Seed, List<XElement> Markers) c) => c.Markers.All(m => m.Name != p.Marker.Name);
                var home = own.FirstOrDefault(c => ReferenceEquals(c.Seed, p.Copy) && Lacks(c));
                if (home.Markers == null)
                {
                    // Several copies may lack the kind (a conflict: copies of another wrapper, by reviewers who did
                    // not all replace this one). The copy count stays the repetition rule's; the revision author
                    // only breaks the tie, so a reviewer's copy of one wrapper pairs with that reviewer's copy of
                    // the other, before document order decides.
                    var author = EnvelopeAuthor(WrapperCopyEnvelope(p.Copy));
                    home = own.FirstOrDefault(c => Lacks(c) && EnvelopeAuthor(WrapperCopyEnvelope(c.Seed)) == author);
                }
                if (home.Markers == null)
                    home = own.FirstOrDefault(Lacks);
                (home.Markers ?? own[0].Markers).Add(p.Marker);
            }
            clusters.AddRange(own);
        }
        return clusters.Select(c => (c.View, c.Markers)).ToList();
    }

    private static int KindOrder(XName kind) =>
        kind == W.commentRangeStart ? 0 : kind == W.commentRangeEnd ? 1 : 2;

    /// <summary>
    /// Partition one comment's one-sided markers (phase B of <see cref="NormalizeComments"/>) into the copies of
    /// the comment the views hold: the <see cref="CopyClusters"/> of its markers inside whole-replaced wrapper
    /// copies, joined by each other marker of the view (a run-level <c>w:ins</c>/<c>w:del</c> marker, or a twin
    /// phase A made of a marker outside the wrapper) in document order — the first copy of its view still lacking
    /// its kind, else the view's first copy. A view with no wrapper copy holds one copy of everything. Returns no
    /// copies when any marker survives both views.
    /// </summary>
    private static List<(RevKind View, List<XElement> Markers)> CommentViewCopies(List<XElement> markers)
    {
        if (markers.Any(m => CommentMarkerView(m) == null))
            return new();
        var copies = CopyClusters(markers);
        foreach (var m in markers.Where(m => ReplacedWrapperCopy(m) == null))
        {
            var view = CommentMarkerView(m)!.Value;
            int at = copies.FindIndex(c => c.View == view && c.Markers.All(x => x.Name != m.Name));
            if (at < 0)
                at = copies.FindIndex(c => c.View == view);
            if (at < 0)
            {
                copies.Add((view, new List<XElement>()));
                at = copies.Count - 1;
            }
            copies[at].Markers.Add(m);
        }
        return copies;
    }

    /// <summary>
    /// Collapse one marker kind of a comment to a single bare survivor (phase A of <see cref="NormalizeComments"/>).
    /// The survivor is picked by POSITION so the collapsed range ENCLOSES the surviving content on BOTH sides, then
    /// lifted bare: the <c>commentRangeStart</c> must precede both the <c>w:del</c> and the <c>w:ins</c> (the
    /// leftmost copy in document order), the <c>commentRangeEnd</c> must follow both (the RIGHTMOST copy). Keeping
    /// a del-side end — even a BARE one that happens to sit before the deleted run — would leave the inserted
    /// (accept) / deleted (reject) content OUTSIDE the range, bracketing nothing for a wholly-rewritten or
    /// wholly-deleted anchor. Position is what matters; the lift is a no-op when the survivor is already bare. The
    /// reference is zero-width: either copy resolves the same.
    /// </summary>
    private static (XElement Survivor, bool Changed) CollapseToSurvivor(List<XElement> sameKind)
    {
        var keep = SurvivorOf(sameKind);
        bool changed = false;
        foreach (var m in sameKind)
            if (!ReferenceEquals(m, keep)) { RemoveCommentMarker(m); changed = true; }
        if (keep.Ancestors().Any(a => a.Name == W.ins || a.Name == W.del) && LiftCommentMarkerBare(keep))
            changed = true;
        return (keep, changed);
    }

    private static XElement SurvivorOf(List<XElement> sameKind) =>
        sameKind[0].Name == W.commentRangeEnd ? sameKind[sameKind.Count - 1] : sameKind[0];

    /// <summary>
    /// A common comment crosses a replaced block wrapper or a moved run. Each view needs its
    /// own complete marker set: the wrapper's markers pair with counterparts in another wrapper or an ordinary
    /// paragraph. Confine bare counterparts to the uncovered view and give shared outside markers one twin
    /// per copy. Phase B then assigns each copy its own comment definition.
    /// </summary>
    private static bool SplitAcrossCommentCopies(List<XElement> markers, RenderState state)
    {
        var shared = new List<List<XElement>>();
        var inside = new List<XElement>();
        static XElement? CopyOwner(XElement marker) => marker.Ancestors().FirstOrDefault(a =>
            a.Name == W.moveFrom || a.Name == W.moveTo || WholeWrapperCopyView(a) is not null);
        static bool InCopy(XElement marker) => CopyOwner(marker) is not null;
        static XElement? Envelope(XElement copy) => copy.Name == W.moveFrom || copy.Name == W.moveTo
            ? copy : WrapperCopyEnvelope(copy);
        foreach (var sameKind in markers.GroupBy(m => m.Name).Select(g => g.ToList()))
        {
            if (sameKind.All(m => !InCopy(m)))
            {
                shared.Add(sameKind);
                continue;
            }
            // A bare counterpart outside an added/removed wrapper belongs only to the other view. Check
            // the resulting coverage before changing any markers, as the block-boundary path does.
            var covered = sameKind.Where(InCopy).Select(CommentMarkerView).Distinct().ToList();
            var views = sameKind.Select(m => CommentMarkerView(m) ??
                (covered.Count == 1 ? covered[0] == RevKind.Ins ? RevKind.Del : RevKind.Ins : (RevKind?)null)).ToList();
            if (!views.Contains(RevKind.Del) || !views.Contains(RevKind.Ins))
                return false;
            inside.AddRange(sameKind);
        }
        if (inside.Count == 0)
            return false;
        var authority = Envelope(CopyOwner(inside.First(InCopy))!);
        ConfineSharedCommentMarkers(inside, InCopy, authority, state);
        var copies = CommentViewCopies(inside)
            .Select(c => (c.View, Envelope: c.Markers.Select(m => CopyOwner(m) is { } copy
                ? Envelope(copy) : m.Ancestors().FirstOrDefault(a => a.Name == W.ins || a.Name == W.del))
                .FirstOrDefault(e => e is not null)))
            .ToList();
        TwinSharedMarkersPerCopy(shared, copies, state);
        return true;
    }

    /// <summary>
    /// A comment both documents have whose range markers between blocks differ, so the block-level marker placement
    /// drew a copy of them per view: a <c>w:del</c> or <c>w:ins</c> written directly in the block stream
    /// (<see cref="IsBlockLevelRevisionMarker"/>), the original's for reject and the revised document's for accept
    /// (issues #1174, #1175). Phase A's collapse would make one view's copy serve both and corrupt the other, so
    /// such copies are never collapsed. A marker of the same kind shown in both views (an inline one the fine path
    /// kept bare) is confined to the views no block-level copy covers. When both views then hold a copy of their
    /// own, the markers both views still share (typically the reference, in an equal paragraph) are given a twin
    /// per view, as for a comment straddling a replaced wrapper (<see cref="SplitAcrossCommentCopies"/>),
    /// and true is returned: phase B gives each view a comment of its own. Otherwise the caller collapses the rest,
    /// leaving the per-view copies alone (<paramref name="keepBlockCopies"/>) unless a view would be left with half
    /// a range, when they collapse too. Every revision minted here takes the author and date of the copies between
    /// blocks.
    /// </summary>
    private static bool SplitAroundBlockLevelCopies(List<XElement> markers, RenderState state, ref bool changed,
        out bool keepBlockCopies)
    {
        keepBlockCopies = false;
        var block = markers.Where(IsBlockLevelRevisionMarker).ToList();
        if (block.Count == 0 || markers.Any(m => ReplacedWrapperCopy(m) is not null))
            return false;
        static RevKind ViewOf(XElement blockMarker) => blockMarker.Parent!.Name == W.del ? RevKind.Del : RevKind.Ins;

        // Each view must end up with a whole range of its own, or none at all: a view left with a start and no end
        // (its other marker was inside a paragraph the other document's copy replaced) would lose its range to
        // phase C. Then the copies collapse into one range as before, which at least keeps one for both views.
        foreach (var view in new[] { RevKind.Del, RevKind.Ins })
        {
            bool Has(XName kind) => markers.Any(m => m.Name == kind && (IsBlockLevelRevisionMarker(m)
                ? ViewOf(m) == view
                : CommentMarkerView(m) == view || CommentMarkerView(m) is null &&
                  !markers.Any(b => b.Name == kind && IsBlockLevelRevisionMarker(b) && ViewOf(b) == view)));
            if (Has(W.commentRangeStart) != Has(W.commentRangeEnd))
                return false;
        }
        keepBlockCopies = true;
        // Every revision this mints is part of the change the copies between blocks record, so it carries their
        // author and date (in a consolidate, the reviewer who moved the range), not the comparison's defaults.
        var authority = block[0].Parent!;
        var live = new List<XElement>(markers);
        changed |= ConfineSharedCommentMarkers(live, IsBlockLevelRevisionMarker, authority, state);

        // One copy per view: the placement draws each side's markers once (a consolidate's reviewers bring a
        // marker once between them), so markers never repeat within a view here, and phase B's clusters, which
        // tell copies apart by where markers repeat, see one copy per view too. A view's twins take the revision
        // details of its first copy between blocks.
        var copies = new List<(RevKind View, XElement? Envelope)>();
        foreach (var view in new[] { RevKind.Del, RevKind.Ins })
        {
            var envelope = block.FirstOrDefault(m => ViewOf(m) == view)?.Parent;
            if (envelope is not null || live.Any(m => CommentMarkerView(m) == view))
                copies.Add((view, envelope ?? authority));
        }
        if (!copies.Any(c => c.View == RevKind.Del) || !copies.Any(c => c.View == RevKind.Ins))
            return false;

        var shared = live.GroupBy(m => m.Name).Select(g => g.ToList())
            .Where(sameKind => sameKind.Any(m => CommentMarkerView(m) is null))
            .ToList();
        TwinSharedMarkersPerCopy(shared, copies, state);
        return true;
    }

    /// <summary>A bare marker beside a view-specific copy serves only the views not already covered by that
    /// copy. Shared by wrapper and block-boundary reconciliation; all placement stays at the source position.</summary>
    private static bool ConfineSharedCommentMarkers(List<XElement> live, Func<XElement, bool> inCopy,
        XElement? authority, RenderState state)
    {
        bool changed = false;
        foreach (var sameKind in live.GroupBy(m => m.Name).Select(g => g.ToList()).ToList())
        {
            var covered = sameKind.Where(inCopy).Select(CommentMarkerView).Distinct().ToList();
            if (covered.Count == 0)
                continue;
            foreach (var marker in sameKind.Where(m => !inCopy(m) && CommentMarkerView(m) is null))
            {
                if (covered.Count == 2)
                {
                    RemoveCommentMarker(marker);
                    live.Remove(marker);
                }
                else
                    WrapMarkerInRevision(marker, covered[0] == RevKind.Del ? RevKind.Ins : RevKind.Del,
                        new object[]
                        {
                            new XAttribute(W.author, EnvelopeAuthor(authority) ?? state.AuthorOverride ?? state.Settings.AuthorForRevisions),
                            new XAttribute(W.id, state.NextId()),
                            new XAttribute(W.date, (string?)authority?.Attribute(W.date) ?? state.Settings.DateTimeForRevisions),
                        });
                changed = true;
            }
        }
        return changed;
    }

    /// <summary>Give each marker kind in <paramref name="shared"/>, which every view of the comment shows, a twin
    /// per copy, each wrapped in that copy's revision under the author and date of the copy's own envelope, so
    /// every marker of the comment is one-sided.</summary>
    private static void TwinSharedMarkersPerCopy(List<List<XElement>> shared,
        List<(RevKind View, XElement? Envelope)> copies, RenderState state)
    {
        foreach (var sameKind in shared)
        {
            // Each copy takes the marker its own view shows (the leftmost start, the rightmost end), falling back
            // to the phase A survivor when its view shows none (the fine path drew the marker only inside the
            // other view's insertion or deletion). Markers no copy takes are dropped.
            var chosen = copies.Select(c =>
            {
                var visible = sameKind.Where(m => CommentMarkerView(m) is null || CommentMarkerView(m) == c.View).ToList();
                return SurvivorOf(visible.Count > 0 ? visible : sameKind);
            }).ToList();
            foreach (var m in sameKind)
                if (!chosen.Contains(m))
                    RemoveCommentMarker(m);
            foreach (var marker in chosen.Distinct().ToList())
            {
                var users = Enumerable.Range(0, copies.Count).Where(i => ReferenceEquals(chosen[i], marker)).ToList();
                if (users.Count == 1 && CommentMarkerView(marker) == copies[users[0]].View)
                    continue; // already drawn in that copy's view alone
                if (marker.Ancestors().Any(a => a.Name == W.ins || a.Name == W.del))
                    LiftCommentMarkerBare(marker);
                var target = marker.Name == W.commentReference ? IsolateReferenceRun(marker, state) : marker;
                var anchor = target;
                for (int u = 0; u < users.Count; u++)
                {
                    var twin = target;
                    if (u > 0)
                    {
                        twin = FreshenRevisionIds(new XElement(target), state);
                        anchor.AddAfterSelf(twin);
                    }
                    var (view, envelope) = copies[users[u]];
                    var revision = WrapMarkerInRevision(twin.Name == W.r ? twin.Element(W.commentReference)! : twin, view,
                        new object[]
                        {
                            new XAttribute(W.author, EnvelopeAuthor(envelope) ?? state.AuthorOverride ?? state.Settings.AuthorForRevisions),
                            new XAttribute(W.id, state.NextId()),
                            new XAttribute(W.date, (string?)envelope?.Attribute(W.date) ?? state.Settings.DateTimeForRevisions),
                        });
                    anchor = revision ?? anchor;
                }
            }
        }
    }

    private static string? EnvelopeAuthor(XElement? envelope) => (string?)envelope?.Attribute(W.author);

    /// <summary>The nearest block wrapper around <paramref name="marker"/> emitted as a whole deleted or inserted
    /// copy, or null.</summary>
    private static XElement? ReplacedWrapperCopy(XElement marker) =>
        marker.Ancestors().FirstOrDefault(a => WholeWrapperCopyView(a) != null);

    /// <summary>The <c>w:customXmlDelRangeStart</c>/<c>w:customXmlInsRangeStart</c> that opens the revision
    /// range marking <paramref name="copy"/> as a whole deleted or inserted copy (it carries the copy's author and
    /// date), or null when it cannot be found.</summary>
    private static XElement? WrapperCopyEnvelope(XElement copy)
    {
        var content = copy.Name == W.sdt ? copy.Element(W.sdtContent) : copy;
        var end = content?.Elements().FirstOrDefault(e => e.Name != W.customXmlPr);
        if (end == null || (end.Name != W.customXmlDelRangeEnd && end.Name != W.customXmlInsRangeEnd))
            return null;
        var startName = end.Name == W.customXmlDelRangeEnd ? W.customXmlDelRangeStart : W.customXmlInsRangeStart;
        var id = (string?)end.Attribute(W.id);
        bool Opens(XElement s) => (string?)s.Attribute(W.id) == id;
        return copy.ElementsBeforeSelf(startName).LastOrDefault(Opens)
            ?? copy.AncestorsAndSelf().Last().Descendants(startName).FirstOrDefault(Opens);
    }

    /// <summary>Give every tracked-revision element in <paramref name="clone"/> (a run property change, say) a
    /// fresh <c>w:id</c>, so a copy never repeats its original's revision ids; the two ends of a range keep one
    /// shared fresh id. Returns <paramref name="clone"/>.</summary>
    private static XElement FreshenRevisionIds(XElement clone, RenderState state)
    {
        var ranges = new Dictionary<(XName, string), string>();
        foreach (var rev in clone.DescendantsAndSelf().Where(e => TrackedRevisionNames.Contains(e.Name)))
        {
            if (rev.Attribute(W.id) is not { } id)
                continue;
            var startName = PreservedRangeEnds.ContainsKey(rev.Name) ? rev.Name
                : PreservedRangeStarts.TryGetValue(rev.Name, out var s) ? s : null;
            if (startName == null)
                id.Value = state.NextId().ToString(System.Globalization.CultureInfo.InvariantCulture);
            else if (ranges.TryGetValue((startName, id.Value), out var shared))
                id.Value = shared;
            else
                id.Value = ranges[(startName, id.Value)] = state.NextId().ToString(System.Globalization.CultureInfo.InvariantCulture);
        }
        return clone;
    }

    /// <summary>Give a <c>w:commentReference</c> a run of its own (keeping the host run's properties) by splitting
    /// any other content of its run into runs before and after it, and return that run. Each split-off run's
    /// properties are a copy, so their revision ids are made fresh.</summary>
    private static XElement IsolateReferenceRun(XElement reference, RenderState state)
    {
        var run = reference.Parent!;
        var content = run.Elements().Where(e => e.Name != W.rPr).ToList();
        if (content.Count == 1)
            return run;
        var rPr = run.Element(W.rPr);
        int at = content.IndexOf(reference);
        foreach (var e in content)
            e.Remove();
        bool first = true;
        XElement Piece(IEnumerable<XElement> children)
        {
            var piece = new XElement(W.r, run.Attributes(), rPr == null ? null : new XElement(rPr), children);
            if (!first)
                FreshenRevisionIds(piece, state);
            first = false;
            return piece;
        }
        var pieces = new List<XElement>();
        if (at > 0)
            pieces.Add(Piece(content.Take(at)));
        var own = Piece(new[] { reference });
        pieces.Add(own);
        if (at < content.Count - 1)
            pieces.Add(Piece(content.Skip(at + 1)));
        run.ReplaceWith(pieces);
        return own;
    }

    /// <summary>
    /// The one revision view a comment marker toggles with — <see cref="RevKind.Del"/> when only reject keeps
    /// it, <see cref="RevKind.Ins"/> when only accept does — or null when it survives both. The nearest
    /// tracked context decides: a <c>w:del</c>/<c>w:ins</c> wrapper around it, or a block wrapper
    /// (<c>w:sdt</c>/<c>w:customXml</c>) emitted as a whole deleted or inserted copy. The second matters for a
    /// marker BETWEEN a replaced wrapper's blocks: it carries no run revision of its own, yet it exists in only
    /// that copy's view, exactly like the copy's run content.
    /// </summary>
    private static RevKind? CommentMarkerView(XElement marker)
    {
        foreach (var a in marker.Ancestors())
        {
            if (CommentRevisionView(a.Name) is { } revision)
                return revision;
            if (WholeWrapperCopyView(a) is { } view)
                return view;
        }
        return null;
    }

    // A move source survives rejection and a destination survives acceptance. Each copy goes
    // through the same definition and marker reconciliation as a deleted or inserted copy.
    private static RevKind? CommentRevisionView(XName name) =>
        name == W.del || name == W.moveFrom ? RevKind.Del :
        name == W.ins || name == W.moveTo ? RevKind.Ins : null;

    /// <summary>The view of the nearest block wrapper around <paramref name="marker"/> that is emitted as a whole
    /// deleted or inserted copy, or null when no such wrapper encloses it (run-level <c>w:ins</c>/<c>w:del</c>
    /// are not consulted).</summary>
    private static RevKind? ReplacedWrapperCopyView(XElement marker) =>
        marker.Ancestors().Select(WholeWrapperCopyView).FirstOrDefault(v => v != null);

    /// <summary>The view of <paramref name="element"/> when it is a <c>w:sdt</c>/<c>w:customXml</c> emitted as a
    /// whole deleted or inserted copy; otherwise null.</summary>
    private static RevKind? WholeWrapperCopyView(XElement element)
    {
        var content = element.Name == W.sdt ? element.Element(W.sdtContent) : element.Name == W.customXml ? element : null;
        return content != null && Internal.StructuredRevisionOps.TrackedWrapperIsDeleted(content) is { } deleted
            ? deleted ? RevKind.Del : RevKind.Ins
            : null;
    }

    /// <summary>True iff the comment marker sits at the paragraph/body run level (its ancestors up to the
    /// enclosing <c>w:p</c>/<c>w:body</c>/<c>w:tc</c> (or a header or footer root) are only run-level wrappers — including the <c>w:r</c> that
    /// hosts a <c>w:commentReference</c> — or the content of a <c>w:sdt</c> or a block-level <c>w:customXml</c>
    /// wrapper). A marker reached through opaque content (math, drawing, textbox) is part of that element's content
    /// hash and must NOT be reconciled; neither is one inside an inline <c>w:customXml</c>, which the fine path
    /// emits whole inside a single <c>w:ins</c>/<c>w:del</c> so its markers already toggle with that copy and
    /// cannot be lifted out of it.</summary>
    internal static bool IsRunLevelCommentMarker(XElement marker)
    {
        static bool IsBlockCustomXml(XElement e) => e.Name == W.customXml && !e.Ancestors(W.p).Any();
        for (var a = marker.Parent; a != null; a = a.Parent)
        {
            if (a.Name == W.p || a.Name == W.body || a.Name == W.tc || a.Name == W.hdr || a.Name == W.ftr)
                return true;
            if (a.Name != W.r && CommentRevisionView(a.Name) is null && a.Name != W.hyperlink &&
                a.Name != W.sdt && a.Name != W.sdtContent && !IsBlockCustomXml(a) && a.Name != W.smartTag &&
                a.Name != W.fldSimple)
                return false;
        }
        return false;
    }

    /// <summary>Remove a comment marker, dropping an emptied <c>w:ins</c>/<c>w:del</c> wrapper. A
    /// <c>w:commentReference</c> lives in a <c>w:r</c>: drop the whole run when it carries no text, else just the
    /// reference element.</summary>
    private static void RemoveCommentMarker(XElement marker)
    {
        if (marker.Name == W.commentReference)
        {
            var run = marker.Parent;
            if (run is { Name: var n } && n == W.r &&
                !run.Elements().Any(e => e.Name == W.t || e.Name == W.delText))
            {
                var wrapper = run.Parent;
                run.Remove();
                if (wrapper != null && (wrapper.Name == W.ins || wrapper.Name == W.del) && !wrapper.Elements().Any())
                    wrapper.Remove();
                return;
            }
            marker.Remove();
            return;
        }
        var parent = marker.Parent;
        if (parent == null)
            return;
        marker.Remove();
        if ((parent.Name == W.ins || parent.Name == W.del) && parent.Parent != null && !parent.Elements().Any())
            parent.Remove();
    }

    /// <summary>Lift a comment marker out of its sole-child <c>w:ins</c>/<c>w:del</c> wrapper to bare (a start
    /// before the wrapper, an end after; a reference run via <see cref="LiftRunBare"/>) so it survives BOTH
    /// accept and reject. Returns true if it moved.</summary>
    private static bool LiftCommentMarkerBare(XElement marker)
    {
        if (marker.Name == W.commentReference)
        {
            var run = marker.Parent;
            return run is { Name: var rn } && rn == W.r && LiftRunBare(run);
        }
        var parent = marker.Parent;
        if (parent == null || (parent.Name != W.ins && parent.Name != W.del) || parent.Parent == null)
            return false;
        marker.Remove();
        if (marker.Name == W.commentRangeEnd) parent.AddAfterSelf(marker);
        else parent.AddBeforeSelf(marker);
        if (!parent.Elements().Any())
            parent.Remove();
        return true;
    }

    /// <summary>Carry the dedup clones' threading metadata: for each original paraId in
    /// <paramref name="freshParaIds"/>, clone its <c>commentsExtended</c> (<c>w15:commentEx</c>) and
    /// <c>commentsIds</c> (<c>w16cid:commentId</c>) entries under the clone's fresh paraId. A cloned reply's
    /// <c>paraIdParent</c> is re-pointed at its parent's clone when the parent was cloned too, so the reject-side
    /// thread links reject-side comments only; a parent that was not cloned is shared by both views and stays
    /// the link. Each cloned <c>commentId</c> gets a fresh <c>durableId</c>, never the original's. No-op for an
    /// absent part or entry.</summary>
    private static void CloneThreadingEntries(MainDocumentPart main, IReadOnlyDictionary<string, string> freshParaIds)
    {
        if (freshParaIds.Count == 0)
            return;
        var exRoot = main.WordprocessingCommentsExPart?.GetXDocument().Root;
        if (exRoot != null)
        {
            bool changed = false;
            foreach (var src in exRoot.Elements(W15ns + "commentEx").ToList())
            {
                if ((string?)src.Attribute(W15ns + "paraId") is not { } oldPara
                    || !freshParaIds.TryGetValue(oldPara, out var freshPara))
                    continue;
                var copy = new XElement(src);
                copy.SetAttributeValue(W15ns + "paraId", freshPara);
                if ((string?)src.Attribute(W15ns + "paraIdParent") is { } parent
                    && freshParaIds.TryGetValue(parent, out var freshParent))
                    copy.SetAttributeValue(W15ns + "paraIdParent", freshParent);
                exRoot.Add(copy);
                changed = true;
            }
            if (changed)
                main.WordprocessingCommentsExPart!.PutXDocument();
        }
        var idsRoot = main.WordprocessingCommentsIdsPart?.GetXDocument().Root;
        if (idsRoot != null)
        {
            bool changed = false;
            foreach (var src in idsRoot.Elements(W16cidNs + "commentId").ToList())
            {
                if ((string?)src.Attribute(W16cidNs + "paraId") is not { } oldPara
                    || !freshParaIds.TryGetValue(oldPara, out var freshPara))
                    continue;
                var copy = new XElement(src);
                copy.SetAttributeValue(W16cidNs + "paraId", freshPara);
                copy.SetAttributeValue(W16cidNs + "durableId", Internal.CommentOps.NextDurableId(idsRoot));
                idsRoot.Add(copy);
                changed = true;
            }
            if (changed)
                main.WordprocessingCommentsIdsPart!.PutXDocument();
        }
    }

    /// <summary>Wrap a BARE comment or bookmark marker in a <c>w:ins</c>/<c>w:del</c> so it toggles with its
    /// revision side (a right-added or left-deleted comment or bookmark whose marker landed in equal content). The <c>commentReference</c>'s
    /// host <c>w:r</c> is wrapped (a marker element is wrapped directly); both are valid children of
    /// <c>w:ins</c>/<c>w:del</c>.</summary>
    private static void WrapMarkerInRevision(XElement marker, RevKind kind, RenderState state)
    {
        if (marker.Name == W.commentReference && marker.Parent?.Name == W.r)
            IsolateReferenceRun(marker, state);
        WrapMarkerInRevision(marker, kind, state.RevisionAttributes());
    }

    /// <summary>As <see cref="WrapMarkerInRevision(XElement, RevKind, RenderState)"/>, with the revision element's
    /// attributes given; returns the new revision element, or null when the marker is detached.</summary>
    private static XElement? WrapMarkerInRevision(XElement marker, RevKind kind, object[] revisionAttributes)
    {
        var target = marker;
        if (marker.Name == W.commentReference && marker.Parent?.Name == W.r)
            target = marker.Parent;
        if (target.Parent == null)
            return null;
        var rev = new XElement(RevElementName(kind), revisionAttributes);
        target.ReplaceWith(rev);
        rev.Add(target);
        return rev;
    }

    // ----------------------------------------------------------------- bookmark normalization

    /// <summary>
    /// Reconcile bookmark markers in the rendered body and notes so every bookmark has a UNIQUE id, a 1:1
    /// start↔end pairing, and its NAME intact. An edit straddling a bookmark range endpoint — or a
    /// whole-block <c>del(left)+ins(right)</c> bail of a bookmark-bearing paragraph — emits the SAME
    /// bookmark id (and name) on both the <c>w:del</c> (left) and <c>w:ins</c> (right) side, which is
    /// schema-invalid (<c>Sem_UniqueAttributeValue</c>) and ambiguous to any cross-reference resolver.
    /// <para>Two cases, distinguished by whether the bookmark survives as a BARE (untracked) marker:</para>
    /// <list type="bullet">
    /// <item><b>Touches an equal region</b> (a bare endpoint exists): the bookmark is unchanged across the
    /// edit, so collapse it to a SINGLE bare start+end (lift any tracked copy out of its <c>w:ins</c>/
    /// <c>w:del</c> wrapper). It then survives BOTH accept and reject, wrapping the surviving content.</item>
    /// <item><b>Wholly inside a rewritten / whole-block-bailed span</b> (no bare endpoint): a bookmark whose deleted
    /// and inserted copies of one paragraph stand side by side becomes one untracked bookmark
    /// (<see cref="JoinReplacedBookmark"/>, issue #1951), as ECMA-376 keeps one bookmark of a name; any other shape keeps
    /// BOTH tracked copies, renumbered to unique ids, so Accept drops the <c>w:del</c> copy and keeps the <c>w:ins</c>
    /// one and reject the reverse.</item>
    /// </list>
    /// <see cref="PlaceBookmarks"/> then re-places each bookmark that a view still shows elsewhere than its document has it.
    /// Either way the Compare output carries unique, 1:1-paired bookmarks with names intact, so every
    /// <c>REF</c>/<c>PAGEREF</c>/<c>NOTEREF</c>/<c>HYPERLINK \l</c> field and internal hyperlink anchor still
    /// resolves. The blessed <c>WmlComparer</c> oracle strips ALL bookmarks on any edit; this preserves
    /// them.
    /// </summary>
    private static void NormalizeBookmarks(MainDocumentPart main, RenderState state)
    {
        foreach (var (part, root, left, right) in BookmarkStories(main, state.Left, state.RightSource))
            if (CollapseCommonBookmarks(root, left, right))
                part.PutXDocument();
        PlaceBookmarks(main, state.Left, state.RightSource, state);
    }

    /// <summary>The redline's body and each note part, with the names that story holds in each document: a name both hold
    /// there is common to it. Notes are reconciled as the body is (issue #1957).</summary>
    private static List<(OpenXmlPart Part, XElement Root, HashSet<string> Left, HashSet<string> Right)> BookmarkStories(
        MainDocumentPart main, IrDocument left, IrDocument right)
    {
        var stories = new List<(OpenXmlPart Part, XElement Root, HashSet<string> Left, HashSet<string> Right)>();
        if (main.GetXDocument().Root?.Element(W.body) is { } body)
            stories.Add((main, body, BodyBookmarkNames(left), BodyBookmarkNames(right)));
        foreach (var part in new OpenXmlPart?[] { main.FootnotesPart, main.EndnotesPart })
            if (part?.GetXDocument().Root is { } notes)
                stories.Add((part, notes, NoteBookmarkNames(left, notes.Name), NoteBookmarkNames(right, notes.Name)));
        return stories;
    }

    /// <summary>
    /// Steps (B) and (C) of <see cref="NormalizeBookmarks"/>: give every bookmark an id and an end of its own, where each
    /// document has it. A consolidated redline takes them once per reviewer, <paramref name="right"/>. The
    /// bookmarks <paramref name="settled"/> by the merge are left where they are. Returns whether a bookmark changed other
    /// than in its number.
    /// </summary>
    internal static bool PlaceBookmarks(MainDocumentPart main, IrDocument left, IrDocument right, RenderState state,
        IReadOnlyCollection<string>? settled = null)
    {
        // (B) Renumber the remaining duplicate ids — a bookmark wholly inside a rewritten / whole-block span, and
        //     the original's and the revised document's bookmarks that merely share a number (row-level, in
        //     math, …) — document-wide, each start kept paired with its own end (issue #840). Row-level, math and
        //     other-story bookmarks can collide too. It writes back each part it changes.
        BookmarkIds.MakeUnique(main);

        // (B3) Put every bookmark that is still elsewhere where each document has it (issue #1957). A name the revised
        //      document has in another story is not restored in this one.
        var revisedNames = NoteBookmarkNames(right, null);
        var stories = BookmarkStories(main, left, right);
        var changed = new HashSet<OpenXmlPart>();
        bool placed = false;
        foreach (var (part, root, leftNames, rightNames) in stories)
        {
            if (TrackOneSidedBookmarks(root, leftNames, rightNames, state))
                changed.Add(part);
            if (OwnStory(left, root) is { } original && OwnStory(right, root) is { } revised &&
                PlaceBookmarksPerView(root, original, revised,
                    rightNames.Union(leftNames.Except(revisedNames)).Except(settled ?? Array.Empty<string>()).ToList(), state))
            {
                changed.Add(part);
                placed = true;
            }
        }
        if (placed)
            BookmarkIds.MakeUnique(main);

        foreach (var (part, root, _, _) in stories)
            if (CloseBookmarks(root))
                changed.Add(part);
        foreach (var part in changed)
            part.PutXDocument();
        return changed.Count > 0;
    }

    /// <summary>The copy <paramref name="source"/> has of the redline's body or note part <paramref name="story"/>, where its
    /// bookmarks stand.</summary>
    private static XElement? OwnStory(IrDocument source, XElement story)
    {
        var own = source.Sources.Values.Select(document => document.Root)
            .FirstOrDefault(root => root?.Name == (story.Name == W.body ? W.document : story.Name));
        return story.Name == W.body ? own?.Element(W.body) : own;
    }

    /// <summary>The names of the bookmarks in the note part of <paramref name="source"/> whose root is named
    /// <paramref name="root"/> (<c>w:footnotes</c> or <c>w:endnotes</c>), or in every part when it is null.</summary>
    private static HashSet<string> NoteBookmarkNames(IrDocument source, XName? root) =>
        source.Sources.Values.Where(part => root is null || part.Root?.Name == root).SelectMany(part => part.Descendants(W.bookmarkStart))
            .Select(start => (string?)start.Attribute(W.name)).OfType<string>().Where(name => name.Length > 0).ToHashSet();

    // Consolidate has already selected the reviewers' bookmarks. Join only a complete
    // pair of replacement copies, leaving other ranges to that selection (#1957).
    internal static bool JoinCompositeBookmarks(XElement body)
    {
        var starts = body.Descendants(W.bookmarkStart).Where(IsInWholeBlockRevisedParagraph)
            .Where(IsRunLevelBookmark).GroupBy(e => (string?)e.Attribute(W.name))
            .Where(group => group.Key is { Length: > 0 } && group.Count() == 2).ToList();
        if (starts.Count == 0)
            return false;
        var ends = BookmarkIds.PairedStarts(body).ToLookup(pair => pair.Value, pair => pair.Key);
        bool changed = false;
        foreach (var pair in starts)
        {
            var markers = pair.ToList();
            var paired = markers.SelectMany(start => ends[start]).ToList();
            if (paired.Count == 2 && paired.All(IsInWholeBlockRevisedParagraph))
                changed |= JoinReplacedBookmark(markers, paired, out bool moved) || moved;
        }
        return changed;
    }

    /// <summary>Step (A) of <see cref="NormalizeBookmarks"/> in one story, <paramref name="root"/>: one bookmark for each
    /// name both documents hold there.</summary>
    private static bool CollapseCommonBookmarks(XElement root, HashSet<string> leftNames, HashSet<string> rightNames)
    {
        // Only RUN-LEVEL bookmarks are collapsed, re-homed or repaired here. A bookmark NESTED inside opaque
        // content (a math m:oMath, a w:drawing, a textbox) moves and toggles with its host, so it is never
        // removed or lifted; (B) may still renumber it, since the IR leaves bookmark ids out of the host's hash.
        var starts = root.Descendants(W.bookmarkStart).Where(IsRunLevelBookmark).ToList();
        var ends = root.Descendants(W.bookmarkEnd).Where(IsRunLevelBookmark).ToList();
        if (starts.Count == 0 && ends.Count == 0)
            return false;

        static string? IdOf(XElement e) => (string?)e.Attribute(W.id);

        bool changed = false;

        // Resolve the pairs while both revisions still identify their source. Folding one bookmark
        // changes its end's id and removes the tracked paragraph marks. Looking up the next name by
        // id alone can then steal that end, or an unrelated end carried from the original document.
        var pairedStarts = BookmarkIds.PairedStarts(root);

        // (A) Identity-aware collapse. A bookmark present in BOTH sources is UNCHANGED by the edit (only the text
        // around it moved), so it should be a single BARE pair that survives accept AND reject — collapsing the
        // del/ins copies (or recovering a side the dense-layout renderer dropped, which would otherwise leave the
        // bookmark surviving only one resolution). EXCEPTION: a whole-block-bailed paragraph (its paragraph mark
        // is itself tracked) cannot host a bare marker that survives both exactly: two copies side by side are folded
        // into one paragraph around one bookmark (JoinReplacedBookmark), and other shapes keep both, for (B) to renumber unique. A genuinely inserted /
        // deleted bookmark (one source only) keeps its w:ins/w:del context untouched.
        foreach (var grp in starts.Where(s => (string?)s.Attribute(W.name) != null)
                     .GroupBy(s => (string)s.Attribute(W.name)!).ToList())
        {
            var name = grp.Key;
            var nameStarts = grp.ToList();

            bool common = leftNames.Contains(name) && rightNames.Contains(name);
            if (!common)
                continue; // inserted/deleted: leave revision context; (B)/(C) keep ids unique + paired
            // An in-place replacement can have a single start but an end on each side. Keep
            // both candidates unless the end belongs to a different bookmark with the same id.
            var ids = nameStarts.Select(IdOf).OfType<string>().ToHashSet();
            var nameEnds = ends.Where(e => IdOf(e) is { } id && ids.Contains(id) &&
                (!pairedStarts.TryGetValue(e, out var start) || (string?)start.Attribute(W.name) == name)).ToList();
            if (nameStarts.Concat(nameEnds).Any(IsInWholeBlockRevisedParagraph))
            {
                // A paragraph replaced whole: its deleted and its inserted copy each carry the bookmark (issue #1951).
                changed |= JoinReplacedBookmark(nameStarts, nameEnds, out bool moved) || moved;
                continue;
            }
            if (nameStarts.Concat(nameEnds).Any(IsBlockLevelRevisionMarker))
                continue; // a copy per side between blocks: the block placement found no boundary both share

            // Enclose both revision copies: a replacement may emit the insertion before the deletion.
            // Keeping the first end would leave the deleted text outside the bookmark on reject.
            var keepStart = nameStarts[0];
            var keepEnd = nameEnds.LastOrDefault();
            foreach (var s in nameStarts)
                if (!ReferenceEquals(s, keepStart)) { RemoveBookmarkMarker(s); changed = true; }
            foreach (var e in nameEnds)
                if (!ReferenceEquals(e, keepEnd)) { RemoveBookmarkMarker(e); changed = true; }
            if (LiftBookmarkBare(keepStart)) changed = true;
            if (keepEnd != null)
            {
                if (LiftBookmarkBare(keepEnd)) changed = true;
                if (IdOf(keepEnd) != IdOf(keepStart))
                {
                    keepEnd.SetAttributeValue(W.id, IdOf(keepStart));
                    changed = true;
                }
            }
        }

        return changed;
    }

    /// <summary>Step (B2) of <see cref="NormalizeBookmarks"/> in one story, <paramref name="root"/>.</summary>
    private static bool TrackOneSidedBookmarks(XElement root, HashSet<string> leftNames, HashSet<string> rightNames, RenderState state)
    {
        static string? IdOf(XElement e) => (string?)e.Attribute(W.id);
        bool changed = false;
        // (B2) A bookmark only one document has can straddle unchanged content: the revised document's bookmark
        //     opens in a paragraph both documents share and closes in an inserted one. Its bare start would
        //     survive reject without its end, so it takes the tracked end's revision context.
        var runLevelEnds = root.Descendants(W.bookmarkEnd).Where(IsRunLevelBookmark)
            .GroupBy(e => IdOf(e) ?? "").Where(g => g.Count() == 1).ToDictionary(g => g.Key, g => g.Single());
        foreach (var start in root.Descendants(W.bookmarkStart).Where(IsRunLevelBookmark).ToList())
        {
            var name = (string?)start.Attribute(W.name);
            if (name == null || leftNames.Contains(name) == rightNames.Contains(name)
                || !runLevelEnds.TryGetValue(IdOf(start) ?? "", out var end))
                continue;
            var kind = rightNames.Contains(name) ? RevKind.Ins : RevKind.Del;
            foreach (var marker in new[] { start, end })
                if (!IsTrackedBookmarkMarker(marker))
                {
                    WrapMarkerInRevision(marker, kind, state);
                    changed = true;
                }
        }

        return changed;
    }

    /// <summary>Step (C) of <see cref="NormalizeBookmarks"/> in one story, <paramref name="root"/>.</summary>
    private static bool CloseBookmarks(XElement root)
    {
        static string? IdOf(XElement e) => (string?)e.Attribute(W.id);
        bool changed = false;
        // (C) Reconcile pairing — GUARANTEE every run-level bookmarkStart has a matching bookmarkEnd and vice
        //     versa. A cross-paragraph range whose far endpoint lands in a churned span can be dropped by the
        //     token-diff renderer in dense, overlapping-bookmark layouts (the NVCA _DV_/_cp_text_ content-region
        //     bookmarks); a post-render guarantee keeps the output schema-sound and every cross-reference
        //     resolvable regardless of that edge. An orphaned START (its END was dropped) is re-closed with a
        //     synthetic zero-width end in the start's own revision context (so accept/reject keep it together);
        //     an orphaned END (its START — the name carrier — was dropped) is removed (nothing can reference a
        //     nameless marker). Faithful to the structure round-trip: the bookmark NAME survives and resolves.
        //     Only run-level markers are repaired, but a counterpart counts wherever it sits: a run-level start
        //     closed by a row- or table-level end is paired, and re-closing it would repeat the id (issue #840).
        var startById = root.Descendants(W.bookmarkStart).Where(IsRunLevelBookmark)
            .GroupBy(s => IdOf(s) ?? "").ToDictionary(g => g.Key, g => g.ToList());
        var endById = root.Descendants(W.bookmarkEnd).Where(IsRunLevelBookmark)
            .GroupBy(e => IdOf(e) ?? "").ToDictionary(g => g.Key, g => g.ToList());
        var anyStarts = root.Descendants(W.bookmarkStart).GroupBy(s => IdOf(s) ?? "")
            .ToDictionary(g => g.Key, g => g.Count());
        var anyEnds = root.Descendants(W.bookmarkEnd).GroupBy(e => IdOf(e) ?? "")
            .ToDictionary(g => g.Key, g => g.Count());
        foreach (var (id, sl) in startById)
        {
            int have = anyEnds.GetValueOrDefault(id);
            for (int k = have; k < sl.Count; k++)
            {
                sl[k].AddAfterSelf(new XElement(W.bookmarkEnd, new XAttribute(W.id, id)));
                changed = true;
            }
        }
        foreach (var (id, el) in endById)
        {
            int have = anyStarts.GetValueOrDefault(id);
            for (int k = have; k < el.Count; k++)
            {
                RemoveBookmarkMarker(el[k]);
                changed = true;
            }
        }

        return changed;
    }

    /// <summary>
    /// Keep one bookmark of a name both documents have whose paragraph is replaced whole (issues #1951, #1957). The deleted
    /// and the inserted copy of the paragraph each held it, so the redline as stored named it twice. ECMA-376 keeps the
    /// first bookmark of a name and says the others should be ignored, so a reader following it found the bookmark in only
    /// one view. Each end of the bookmark is either one marker both views keep, in a paragraph neither replaced, or a copy
    /// on each side, each in a paragraph replaced whole. The two paragraphs holding the copies of an end are put side by
    /// side in their run of paragraphs replaced whole (<see cref="BringReplacedCopiesTogether"/>) and made one paragraph,
    /// their content alternating between the bookmarks both hold (<see cref="FoldReplacedCopies"/>); one copy of each end
    /// is then kept, untracked: Accept All keeps the bookmark around the inserted text and Reject All around the deleted
    /// text, each exactly. Any other bookmark both documents have in the copies is then in one paragraph edited in place,
    /// where the caller's rule for such a paragraph keeps one of it too. Returns false, each copy keeping its bookmark, for
    /// any other shape; a reordering or a fold already made then stays, as it changes neither view, and
    /// <paramref name="moved"/> says whether there was one.
    /// </summary>
    private static bool JoinReplacedBookmark(List<XElement> starts, List<XElement> ends, out bool moved)
    {
        moved = false;
        // One marker both views keep, or a copy in a paragraph replaced whole on each side.
        static List<XElement>? Copies(List<XElement> markers) =>
            markers.Count == 1 && !IsTrackedBookmarkMarker(markers[0]) ||
            markers.Count == 2 && markers.All(IsInWholeBlockRevisedParagraph) &&
            WholeBlockRevision(markers[0].Ancestors(W.p).First()) != WholeBlockRevision(markers[1].Ancestors(W.p).First())
                ? markers.OrderBy(m => m, Comparer<XElement>.Create((x, y) => XNode.DocumentOrderComparer.Compare(x, y))).ToList()
                : null;
        if (Copies(starts) is not { } startCopies || Copies(ends) is not { } endCopies || startCopies.Count + endCopies.Count == 2)
            return false;
        foreach (var copies in new[] { startCopies, endCopies }.Where(c => c.Count == 2))
        {
            var (first, second) = (copies[0].Ancestors(W.p).First(), copies[1].Ancestors(W.p).First());
            if (first == second)
                continue; // the start's copies already made this pair one paragraph
            // Never move the opening of a spanning field across another paragraph.
            if (first.ElementsAfterSelf().FirstOrDefault() != second && (OpensField(first) || OpensField(second)))
                return false;
            if (!IsWholeCopy(first, WholeBlockRevision(first)!) || !IsWholeCopy(second, WholeBlockRevision(second)!) ||
                !BringReplacedCopiesTogether(first, second, ref moved) ||
                !FoldReplacedCopies(first, second, zipAtBookmarks: true))
                return false;
            moved = true;
        }
        var (start, end) = (startCopies[0], endCopies[^1]);
        foreach (var other in startCopies.Skip(1).Concat(endCopies.SkipLast(1)))
            RemoveBookmarkMarker(other);
        LiftBookmarkBare(start);
        LiftBookmarkBare(end);
        end.SetAttributeValue(W.id, (string?)start.Attribute(W.id));
        return true;
    }

    private static bool OpensField(XElement paragraph) =>
        IrReader.UnmatchedFieldCharacterTypes(paragraph.Descendants(W.fldChar)).Contains("begin");

    /// <summary>
    /// Put two copies of a paragraph replaced whole, one inserted and one deleted, side by side, the earlier first, by
    /// reordering the run of paragraphs replaced whole between them (issue #1957): those replaced as the earlier copy is go
    /// after the later copy, and the others before the earlier one. A run of paragraphs replaced whole is drawn as all its
    /// inserted paragraphs and then all its deleted ones, so the copies of any paragraph but the first stand apart. Each
    /// view keeps one side's paragraphs only, in the same order as before. Returns false, changing nothing, when anything
    /// stands between the copies but a paragraph replaced whole that holds nothing outside its revision
    /// (<see cref="OnlyItsRevision"/>) and no part of a field spanning paragraphs, as the field pass requires of the
    /// paragraphs it moves.
    /// </summary>
    private static bool BringReplacedCopiesTogether(XElement x, XElement y, ref bool moved)
    {
        var (first, second) = XNode.DocumentOrderComparer.Compare(x, y) < 0 ? (x, y) : (y, x);
        if (first.Parent != second.Parent)
            return false;
        var between = first.ElementsAfterSelf().TakeWhile(e => e != second).ToList();
        if (between.Any(e => e.Name != W.p || !OnlyItsRevision(e) || IrReader.UnmatchedFieldCharacterTypes(e.Descendants(W.fldChar)).Any()))
            return false;
        if (between.Count == 0)
            return true;
        moved = true;
        var kind = WholeBlockRevision(first);
        between.ForEach(e => e.Remove());
        first.AddBeforeSelf(between.Where(e => WholeBlockRevision(e) != kind));
        second.AddAfterSelf(between.Where(e => WholeBlockRevision(e) == kind));
        return true;
    }

    /// <summary>The set of body bookmark NAMES in a source IR document — scanned from each block's provenance
    /// source element (bookmarks are dropped from the IR model by rule N3 but retained on the source XML). Used
    /// to classify a rendered bookmark as common (in both sources) / inserted / deleted for round-trip-correct
    /// normalization.</summary>
    /// <summary>
    /// Carry into <paramref name="emittedBase"/> each new bookmark from a reviewer who left its paragraph's
    /// text equal. Original-view offsets place markers around other reviewers' text revisions, and each
    /// marker is wrapped as its own reviewer's insertion. The IR leaves bookmarks out (rule N3), so such a
    /// paragraph is equal and the base copy is emitted; without this, a reviewer's bookmark that opens here
    /// and closes in an inserted paragraph lost its start and then, as an orphan, its end (issue #864).
    /// Accept keeps the carried marker and reject drops it, as with the reviewer's other insertions.
    /// </summary>
    internal static void CarryReviewerOnlyBookmarks(
        XElement emittedBase,
        IReadOnlyList<IrEqualReviewerMarkers> reviewers,
        IrDocument baseIr,
        IReadOnlyList<IrDocument> reviewerIrs,
        RenderState state)
    {
        CarryReviewerOnlyBookmarks(emittedBase, reviewers
            .Where(r => r.Reviewer >= 0 && r.Reviewer < reviewerIrs.Count)
            .Select(r => (r.Reviewer, Source: SourceElement(r.Anchor, reviewerIrs[r.Reviewer]), r.Author))
            .Where(r => r.Source is not null).Select(r => (r.Reviewer, r.Source!, r.Author)), baseIr, state);
    }

    /// <summary>
    /// Carry into a block emitted from one source the comments and bookmarks inside its paragraphs that each of
    /// <paramref name="reviewers"/> added while leaving the block's text equal: the base's copy, or another
    /// reviewer's edit of it (issue #1812). The IR leaves both kinds of marker out (rule N3), so the emitted copy holds
    /// only its own source's.
    /// </summary>
    internal static void CarryReviewerInlineMarkers(XElement emitted,
        IReadOnlyList<(int Reviewer, XElement Source, string Author)> reviewers, IrDocument baseIr, XElement? baseBlock,
        RenderState state, bool baseCopy = true)
    {
        if (baseBlock is not null && reviewers.Any(r => r.Source.Descendants().Any(e =>
            IrReader.IsRangeAnnotation(e) || e.Name == W.commentReference)))
            foreach (var (source, copy) in baseBlock.DescendantsAndSelf(W.p).Zip(emitted.DescendantsAndSelf(W.p)))
                if (source.Annotation<IrSourceContent>() is { } content && content.Entries.Any(e => e.Source.Name != W.t) &&
                    (baseCopy ? CopyBoundaries.Bind(source, copy) : CopyBoundaries.BindOriginalView(source, copy, content)) is { } boundaries)
                    copy.AddAnnotation(boundaries);
        CarryReviewerComments(new[] { emitted }, reviewers.Select(r => (r.Reviewer, r.Source)), baseBlock, state, originalView: true,
            baseCopy);
        CarryReviewerOnlyBookmarks(emitted, reviewers, baseIr, state);
    }

    /// <summary>Carry into <paramref name="emitted"/> the comment markers each of <paramref name="sources"/> placed where the
    /// base's copy of the block, <paramref name="baseBlock"/>, does not have them (issue #1812): a reviewer's own comment,
    /// or a reviewer's move of a base comment's marker. Only the body's: the merge brings in comment definitions for the
    /// body's references.</summary>
    internal static void CarryReviewerComments(IReadOnlyList<XElement> emitted, IEnumerable<(int Reviewer, XElement Source)> sources,
        XElement? baseBlock, RenderState state, bool originalView, bool baseCopy = false)
    {
        foreach (var (reviewer, source) in sources)
            if (source.Ancestors(W.body).Any())
            {
                var anchors = state.ReviewerComparisons?[reviewer].BaseCommentAnchors;
                CarryMissingComments(emitted, source, baseBlock, originalView, textBoxes: false, state.NextId,
                    id => anchors is not null && anchors.TryGetValue(id, out bool kept) && (!baseCopy || kept));
            }
    }

    internal static void CarryReviewerOnlyBookmarks(XElement emitted,
        IEnumerable<(int Reviewer, XElement Source, string Author)> reviewers, IrDocument baseIr, RenderState state) =>
        CarryMissingBookmarks(emitted, reviewers.Select(r => (r.Reviewer, r.Source, (string?)r.Author)),
            state.BaseBookmarkNames ??= BodyBookmarkNames(baseIr), RevKind.Ins, state);

    /// <summary>
    /// Carry into <paramref name="emitted"/> the bookmarks each source's copy of it has whose names
    /// <paramref name="present"/>, the names of the document the emitted copy came from, lacks: the markers go at their
    /// text offsets and are tracked as <paramref name="kind"/>, credited to the source's author (or the default one).
    /// Consolidate carries a reviewer's new bookmarks as insertions; Compare carries the original's as deletions, so Reject
    /// All restores them (issue #1953). A source keyed below zero is the original of a Compare. Each paragraph carries only
    /// its own markers, not those of a text box in it, which is a paragraph of its own. A bookmark that reaches beyond the
    /// block has the end in it carried, the other end carried into its own block or drawn there from the source: the
    /// inputs' ids were aligned before comparison (<see cref="Internal.BookmarkIds.AlignIds"/>), so the carried end's id
    /// names its own bookmark and no other (issue #1957). With <paramref name="acceptedView"/>, the emitted copy's offsets
    /// are counted with its own pending changes accepted, the view in which it reads as the source does.
    /// </summary>
    private static void CarryMissingBookmarks(XElement emitted, IEnumerable<(int Reviewer, XElement Source, string? Author)> reviewers,
        HashSet<string> present, RevKind kind, RenderState state, bool acceptedView = false)
    {
        static List<XElement> Paragraphs(XElement element) => element.DescendantsAndSelf(W.p).ToList();
        var targets = Paragraphs(emitted);
        var carried = new HashSet<(XElement Target, string Key)>();
        var savedAuthor = state.AuthorOverride;
        foreach (var reviewer in reviewers)
        {
            var sources = Paragraphs(reviewer.Source);
            if (sources.Count != targets.Count)
                continue;
            static bool OwnMarker(XElement e, XElement paragraph) => (e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd) &&
                IsRunLevelBookmark(e) && e.Ancestors(W.p).FirstOrDefault() == paragraph;
            for (int i = 0; i < targets.Count; i++)
            {
                var reviewerParagraph = sources[i];
                // Read once per source part (a note's ids are the note part's): a bookmark-heavy document has many
                // paragraphs that reach here.
                var startNames = reviewerParagraph.Document is { } part ? IrReader.BookmarkNames(part) : new Dictionary<string, string>();
                state.AuthorOverride = reviewer.Author ?? savedAuthor;
                var content = reviewerParagraph.Annotation<IrSourceContent>();
                var physical = content is null ? null : targets[i].Annotation<CopyBoundaries>();
                // Compare copies the revised paragraph. Bind it to the original's positions so a bookmark
                // immediately before or after a tab stays on that side when the deletion is rejected.
                if (kind == RevKind.Del && content is not null && content.Entries.Any(e => e.Source.Name != W.t))
                    physical = acceptedView ? null : CopyBoundaries.BindOriginalView(reviewerParagraph, targets[i], content);
                var widths = physical is null ? null : content!.PlacementWidths();
                int offset = 0;
                foreach (var child in reviewerParagraph.Descendants())
                {
                    if (OwnMarker(child, reviewerParagraph))
                    {
                        var name = child.Name == W.bookmarkStart
                            ? (string?)child.Attribute(W.name)
                            : startNames.GetValueOrDefault((string?)child.Attribute(W.id) ?? "");
                        // One reviewer's copy of a name is enough; a second reviewer's would duplicate it.
                        var key = $"{child.Name.LocalName}:{name}";
                        if (name != null && !present.Contains(name)
                            && state.CompositeBookmarks?.Allows(reviewer.Reviewer, child) != false && carried.Add((targets[i], key)))
                        {
                            var marker = StripUnids(new XElement(child));
                            if (physical is null) InsertAtTextOffset(targets[i], marker, offset, originalView: !acceptedView, state.NextId);
                            else physical.Insert(offset, new() { marker }, state.NextId);
                            WrapMarkerInRevision(marker, kind, state);
                        }
                    }
                    // Offsets count a text box's text, as InsertAtTextOffset places by them, though only the paragraph's own
                    // markers are carried.
                    offset += widths?.GetValueOrDefault(child) ?? (child.Name == W.t ? child.Value.Length : 0);
                }
            }
        }
        state.AuthorOverride = savedAuthor;
    }

    /// <summary>Place the retained ranges on the winning source copy before it is wrapped in revisions.</summary>
    internal static XElement PrepareReplacementCopy(XElement winner, IEnumerable<IrEqualReviewerMarkers> reviewers,
        IrDocument baseIr, IReadOnlyList<IrDocument> reviewerIrs, RenderState state)
    {
        var copy = new XElement(winner);
        var insertions = new Dictionary<int, List<XElement>>();
        var comments = copy.Descendants().Where(IsCommentMarker)
            .Select(m => (m.Name, (string?)m.Attribute(W.id))).ToHashSet();
        var unselected = state.CompositeBookmarks is { } plan
            ? copy.Descendants().Where(m => !plan.Allows(state.RightSourceId, m)).ToHashSet() : null;
        var bookmarks = copy.Descendants(W.bookmarkStart).Where(m => unselected?.Contains(m) != true)
            .Select(e => (string?)e.Attribute(W.name)).ToHashSet();
        state.BaseBookmarkNames ??= BodyBookmarkNames(baseIr);
        var savedAuthor = state.AuthorOverride;
        foreach (var reviewer in reviewers)
        {
            if (reviewer.ReplacementPositions is not { } positions ||
                SourceElement(reviewer.Anchor, reviewerIrs[reviewer.Reviewer]) is not { } source)
                continue;
            var markers = IrReplacementAnnotations.Markers(source).Select(m => m.Element).ToArray();
            var baseComments = state.ReviewerComparisons?[reviewer.Reviewer].BaseCommentAnchors;
            state.AuthorOverride = reviewer.Author;
            var bookmarkIds = new HashSet<string>();
            foreach (var position in positions)
            {
                var marker = markers[position.Ordinal];
                if ((string?)marker.Attribute(W.id) is not { } id) continue;
                if (IsCommentMarker(marker))
                {
                    if (baseComments?.ContainsKey(id) == true || !comments.Add((marker.Name, id))) continue;
                }
                else if (marker.Name == W.bookmarkStart)
                {
                    if ((string?)marker.Attribute(W.name) is not { } name || state.BaseBookmarkNames.Contains(name) ||
                        state.CompositeBookmarks?.Allows(reviewer.Reviewer, marker) == false || !bookmarks.Add(name)) continue;
                    bookmarkIds.Add(id);
                }
                else if (!bookmarkIds.Contains(id)) continue;
                if (!insertions.TryGetValue(position.Offset, out var at))
                    insertions[position.Offset] = at = new();
                var content = StripUnids(new XElement(marker));
                if (marker.Name == W.commentReference)
                    content = new XElement(W.r, marker.Parent?.Element(W.rPr), content);
                var revision = new XElement(W.ins, state.RevisionAttributes(), content);
                (state.ReplacementMarkerOwners ??= new()).Add(revision.Attribute(W.id)!.Value, reviewer.Reviewer);
                at.Add(revision);
            }
        }
        state.AuthorOverride = savedAuthor;
        PlaceOnCopy(winner, copy, insertions);
        if (unselected is not null)
            foreach (var marker in unselected) RemoveBookmarkMarker(marker);
        return copy;
    }

    /// <summary>Split the winning copy at the reader's physical text leaves. Positions at a shared
    /// boundary are inserted together in source order, including the endpoints of a collapsed range.</summary>
    private static void PlaceOnCopy(XElement source, XElement copy, Dictionary<int, List<XElement>> insertions)
    {
        if (insertions.Count == 0 || CopyBoundaries.Bind(source, copy) is not { } positions) return;
        foreach (var (offset, revisions) in insertions.OrderByDescending(p => p.Key))
            positions.Insert(offset, revisions, null);
    }

    // Coordinates come from the reader. A source copy may gain revision wrappers and split runs
    // as reviewers contribute markers, so retain the physical leaves and update just the split.
    private sealed class CopyBoundaries(XElement paragraph, List<(XElement Leaf, int Start, int End)> leaves, bool originalView = false)
    {
        private readonly Dictionary<int, XElement> _lastAt = new();

        internal static CopyBoundaries? Bind(XElement source, XElement copy)
        {
            if (source.Annotation<IrSourceContent>() is not { } content) return null;
            var widths = content.PlacementWidths();
            var names = widths.Keys.Select(e => e.Name).ToHashSet();
            var originals = source.Descendants().Where(e => names.Contains(e.Name));
            using var copies = copy.Descendants().Where(e => names.Contains(e.Name)).GetEnumerator();
            var leaves = new List<(XElement, int, int)>();
            int offset = 0;
            foreach (var element in originals)
            {
                if (!copies.MoveNext() || copies.Current.Name != element.Name ||
                    element.Name == W.t && copies.Current.Value != element.Value) return null;
                if (!widths.TryGetValue(element, out int width)) continue;
                leaves.Add((copies.Current, offset, offset + width));
                offset += width;
            }
            return copies.MoveNext() ? null : new(copy, leaves);
        }

        // An edited copy can split a text leaf into several runs, insert text, or turn it into
        // delText. Bind its original view to the reader's coordinates, including each atomic
        // carrier's width. A surviving leaf then places the marker inside its actual container.
        internal static CopyBoundaries? BindOriginalView(XElement source, XElement copy, IrSourceContent content)
        {
            var widths = content.PlacementWidths();
            var atoms = new Dictionary<int, (XName Name, int Width)>();
            var names = new HashSet<XName>();
            var originalText = new System.Text.StringBuilder();
            int length = 0;
            foreach (var element in source.Descendants())
            {
                if (!widths.TryGetValue(element, out int width)) continue;
                if (element.Name == W.t) originalText.Append(element.Value);
                else
                {
                    atoms.Add(length, (element.Name, width));
                    names.Add(element.Name);
                }
                length += width;
            }

            IEnumerable<XElement> OriginalLeaves(XElement container)
            {
                foreach (var child in container.Elements())
                {
                    if (child.Name == W.ins || child.Name == W.moveTo || child.Name == W.p ||
                        child.Name == W.pPr || child.Name == W.rPr || child.Name == W.sdtPr) continue;
                    if (child.Name == W.t || child.Name == W.delText || names.Contains(child.Name)) yield return child;
                    else foreach (var leaf in OriginalLeaves(child)) yield return leaf;
                }
            }

            var leaves = new List<(XElement, int, int)>();
            int offset = 0, matchedAtoms = 0, textOffset = 0;
            string text = originalText.ToString();
            foreach (var leaf in OriginalLeaves(copy))
            {
                int width;
                if (leaf.Name == W.t || leaf.Name == W.delText)
                {
                    string value = leaf.Value;
                    if (!text.AsSpan(textOffset).StartsWith(value.AsSpan(), StringComparison.Ordinal)) return null;
                    width = value.Length;
                    textOffset += width;
                }
                else
                {
                    if (!atoms.TryGetValue(offset, out var atom) || atom.Name != leaf.Name) return null;
                    width = atom.Width;
                    matchedAtoms++;
                }
                if (width > 0) leaves.Add((leaf, offset, offset + width));
                offset += width;
            }
            return offset == length && matchedAtoms == atoms.Count && textOffset == text.Length ? new(copy, leaves, originalView: true) : null;
        }

        internal void Insert(int offset, List<XElement> markers, Func<int>? nextId)
        {
            if (_lastAt.TryGetValue(offset, out var previous) && previous.Parent is not null)
            {
                while (previous.Parent is { } wrapper && (wrapper.Name == W.ins || wrapper.Name == W.del)) previous = wrapper;
                previous.AddAfterSelf(markers);
            }
            else if (leaves.Count == 0) paragraph.Add(markers);
            else
            {
                bool start = markers.Any(m => m.DescendantsAndSelf().Any(e => e.Name == W.bookmarkStart || e.Name == W.commentRangeStart));
                int index = leaves.FindLastIndex(l => l.Start < offset || start && l.Start == offset);
                if (index < 0) index = 0;
                var (leaf, first, end) = leaves[index];
                if (originalView && leaf.Ancestors(W.del).Any())
                {
                    // Replacement affinity uses the emitted paragraph's original text offsets. An
                    // earlier textbox is one placement leaf but can contain many characters in that view.
                    int textOffset = leaf.Name == W.t || leaf.Name == W.delText ? offset - first : 0;
                    for (var child = leaf; child != paragraph; child = child.Parent!)
                        foreach (var sibling in child.ElementsBeforeSelf())
                            if (child.Parent != paragraph || sibling.Name != W.pPr)
                                textOffset += OriginalTextLength(sibling);
                    foreach (var marker in markers) InsertAtTextOffset(paragraph, marker, textOffset, true, nextId);
                }
                else if (InsertAtSourceLeaf(leaf, offset - first, end - first, markers, nextId) is { } suffix)
                {
                    leaves[index] = (leaf, first, offset);
                    leaves.Insert(index + 1, (suffix, offset, end));
                }
            }
            _lastAt[offset] = markers[^1];
        }
    }

    private static XElement? InsertAtSourceLeaf(XElement leaf, int at, int width, IEnumerable<XElement> revisions, Func<int>? nextId = null)
    {
        var run = leaf.Parent!;
        bool afterLeaf = at >= width;
        if (run.Name != W.r)
        {
            // A paragraph-level atomic carrier (such as AlternateContent) stays intact.
            if (afterLeaf) leaf.AddAfterSelf(revisions);
            else leaf.AddBeforeSelf(revisions);
            return null;
        }
        var tail = leaf.ElementsAfterSelf().ToList();
        XElement? suffix = null;
        if (at > 0 && !afterLeaf && IsText(leaf))
        {
            suffix = new XElement(leaf);
            suffix.Value = leaf.Value[at..];
            leaf.Value = leaf.Value[..at];
            foreach (var t in new[] { leaf, suffix }) t.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            tail.Insert(0, suffix);
        }
        else if (!afterLeaf) tail.Insert(0, leaf);
        if (tail.Count == 0)
            run.AddAfterSelf(revisions);
        else if (tail[0] == run.Elements().First(e => e.Name != W.rPr))
            run.AddBeforeSelf(revisions);
        else
        {
            var rest = new XElement(W.r, run.Attributes(), run.Element(W.rPr));
            if (nextId is not null)
                foreach (var change in rest.Descendants(W.rPrChange))
                    change.SetAttributeValue(W.id, nextId());
            foreach (var child in tail)
            {
                if (child.Parent is not null) child.Remove();
                rest.Add(child);
            }
            run.AddAfterSelf(revisions, rest);
        }
        return suffix;
    }

    // An annotation placed on the fresh copy already carries its own reviewer's insertion.
    private static bool IsComposedAnnotationRevision(XElement child, RenderState state) =>
        state.ReplacementMarkerOwners is { } markers && child.Name == W.ins &&
        (string?)child.Attribute(W.id) is { } id && markers.ContainsKey(id);

    /// <summary>A block is copied from only one source. Preserve missing comment markers from a counterpart
    /// with the same text at their source offsets, including their order at a shared offset. Common comments stay
    /// bare until NormalizeComments assigns their source view and reviewer. Equal containers pair paragraphs
    /// in order, as their block content is unchanged.</summary>
    internal static void CarryMissingComments(XElement emitted, XElement? source, Func<int>? nextId = null) =>
        CarryMissingComments(new[] { emitted }, source, nextId: nextId);

    /// <summary>
    /// <see cref="CarryMissingComments(XElement, XElement?)"/> for a block emitted as one or more copies (issue #1812):
    /// another reviewer's edit of it, or a paragraph's deleted and inserted copies. Each counterpart paragraph's
    /// comments go into one copy's paragraph at the same position: one with the same text, or else, when
    /// <paramref name="originalView"/> allows, one whose original view (its text without insertions, with deletions) is
    /// the counterpart's text, where the markers go at original-view offsets, around the revisions as a bookmark's do.
    /// A marker <paramref name="baseBlock"/> (the base's copy) has at the same place is the base's: the copies already
    /// place it or drop it, so it is not added, only used to order the markers beside it. A copy holding moved text, a
    /// comment whose markers would come out of order, and, unless <paramref name="textBoxes"/>, a text box's comments,
    /// which a paragraph-level offset cannot reach, are left out.
    /// </summary>
    internal static void CarryMissingComments(IReadOnlyList<XElement> emitted, XElement? source,
        XElement? baseBlock = null, bool originalView = true, bool textBoxes = true, Func<int>? nextId = null,
        Func<string, bool>? notCarried = null)
    {
        if (source is null || !source.Descendants().Any(IsCommentMarker))
            return;
        static List<XElement> Paragraphs(XElement block) =>
            block.Name == W.p ? new List<XElement> { block } : block.Descendants(W.p).ToList();
        static string Text(XElement paragraph) => string.Concat(paragraph.Descendants(W.t).Select(t => t.Value));
        static string OriginalView(XElement element) => element.Name == W.ins ? ""
            : element.Name == W.t || element.Name == W.delText ? element.Value
            : string.Concat(element.Elements().Select(OriginalView));
        List<(XElement Element, int Offset)> Markers(XElement paragraph, bool physical)
        {
            if (physical) return IrReplacementAnnotations.Markers(paragraph).Where(m => IsCommentMarker(m.Element) &&
                m.Element.Attribute(W.id) is not null).ToList();
            int offset = 0;
            var markers = new List<(XElement, int)>();
            foreach (var element in paragraph.Descendants())
            {
                if (element.Name == W.t) offset += element.Value.Length;
                if (IsCommentMarker(element) && element.Attribute(W.id) is not null &&
                    (textBoxes || element.Ancestors(W.p).First() == paragraph))
                    markers.Add((element, offset));
            }
            return markers;
        }
        var originals = Paragraphs(source);
        var copies = emitted.Select(Paragraphs).Where(c => c.Count == originals.Count).ToList();
        var baseParagraphs = baseBlock is null ? null : Paragraphs(baseBlock);
        if (baseParagraphs?.Count != originals.Count)
            baseParagraphs = null;

        for (int i = 0; i < originals.Count; i++)
        {
            var original = originals[i];
            // Preserved input revisions can give an otherwise equal block a different emitted text shape.
            var text = Text(original);
            var candidates = copies.Select(c => c[i])
                .Where(p => !p.Descendants().Any(e => e.Name == W.moveFrom || e.Name == W.moveTo)).ToList();
            bool inOriginalView = false;
            var target = candidates.FirstOrDefault(p => Text(p).Equals(text, StringComparison.Ordinal));
            if (target is null && originalView &&
                (target = candidates.FirstOrDefault(p => OriginalView(p).Equals(text, StringComparison.Ordinal))) is not null)
                inOriginalView = true;
            if (target is null) continue;
            var physical = original.Annotation<IrSourceContent>() is null ? null : target.Annotation<CopyBoundaries>();
            var baseMarkers = baseParagraphs is null ? null : Markers(baseParagraphs[i], physical is not null)
                .Select(m => (m.Element.Name, (string?)m.Element.Attribute(W.id), m.Offset)).ToHashSet();
            // A base marker at its base place stays among the positions: it is not added, but orders the markers beside it.
            var positions = Markers(original, physical is not null)
                .Select(m => (m.Element, m.Offset,
                    Base: baseMarkers?.Contains((m.Element.Name, (string?)m.Element.Attribute(W.id), m.Offset)) == true))
                .Where(m => m.Base || notCarried is null || !notCarried((string)m.Element.Attribute(W.id)!)).ToList();
            if (positions.Count == 0)
                continue;
            if (positions.All(p => p.Base))
                continue;
            CarryCommentMarkers(target, positions, inOriginalView, nextId, physical);
        }
    }

    private static bool IsCommentMarker(XElement element) => element.Name == W.commentRangeStart ||
        element.Name == W.commentRangeEnd || element.Name == W.commentReference;

    private static void CarryCommentMarkers(XElement emitted, IEnumerable<(XElement Element, int Offset, bool Base)> positions,
        bool originalView = false, Func<int>? nextId = null, CopyBoundaries? physical = null)
    {
        var markers = emitted.Descendants().Where(IsCommentMarker)
            .GroupBy(m => (m.Name, (string?)m.Attribute(W.id))).ToDictionary(g => g.Key, g => g.First());
        var carried = new List<(string Id, XElement Content)>();
        XElement? previous = null;
        int previousOffset = -1;
        foreach (var (element, offset, isBase) in positions)
        {
            if ((string?)element.Attribute(W.id) is not { } id)
                continue;
            if (!markers.TryGetValue((element.Name, id), out var marker))
            {
                // The base's own marker, which the copy does not hold: the edit that made the copy dropped it.
                if (isBase)
                    continue;
                marker = StripUnids(new XElement(element));
                var content = marker.Name == W.commentReference
                    ? new XElement(W.r, element.Parent?.Element(W.rPr), marker) : marker;
                if (previous is not null && previousOffset == offset)
                    previous.AddAfterSelf(content);
                else if (physical is not null)
                    physical.Insert(offset, new() { content }, nextId);
                else
                    InsertAtTextOffset(emitted, content, offset, originalView, nextId);
                markers.Add((element.Name, id), marker);
                carried.Add((id, content));
            }
            previous = marker.Name == W.commentReference ? marker.Parent! : marker;
            while (previous.Parent is { } parent && (parent.Name == W.ins || parent.Name == W.del))
                previous = parent;
            previousOffset = offset;
        }
        // A comment whose start, end and reference no longer come in that order (an offset the copy's structure cannot
        // reach) is left out rather than written inside out (issue #1812).
        foreach (var id in carried.Select(c => c.Id).Distinct().ToList())
        {
            int Index(XName name) => markers.TryGetValue((name, id), out var m) && m.Parent is not null
                ? emitted.Descendants().TakeWhile(d => d != m).Count() : -1;
            int start = Index(W.commentRangeStart), end = Index(W.commentRangeEnd), reference = Index(W.commentReference);
            if (start >= 0 && end >= 0 && start > end || end >= 0 && reference >= 0 && end > reference ||
                start >= 0 && reference >= 0 && start > reference)
                foreach (var (_, content) in carried.Where(c => c.Id == id))
                    content.Remove();
        }
    }

    // Text coordinates used when placing annotations around another reviewer's revisions.
    private static int OriginalTextLength(XElement element) => element.Name == W.ins ? 0
        : element.Name == W.t || element.Name == W.delText ? element.Value.Length
        : element.Elements().Sum(OriginalTextLength);

    /// <summary>Insert <paramref name="marker"/> among <paramref name="paragraph"/>'s children where
    /// <paramref name="offset"/> characters of its text precede it, splitting a plain one-text run the offset
    /// falls inside. In the original view, insertions consume no characters and deletions do; bookmark and
    /// comment endpoints stay outside another reviewer's revisions and enclose replacement text at their boundaries.</summary>
    private static void InsertAtTextOffset(XElement paragraph, XElement marker, int offset, bool originalView = false,
        Func<int>? nextId = null)
    {
        static bool ZeroWidthMarker(XElement e) => IsCommentMarker(e) || e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd ||
            (e.Name == W.r || e.Name == W.ins || e.Name == W.del) && e.Elements().Any(x => x.Name != W.rPr) &&
            e.Elements().Where(x => x.Name != W.rPr).All(ZeroWidthMarker);
        // A split copies the revisions on the part it clones; each keeps an id of its own (issue #1812).
        void Renumber(XElement copy)
        {
            if (nextId is null)
                return;
            foreach (var revision in copy.DescendantsAndSelf())
                if ((revision.Name == W.rPrChange || revision.Name == W.ins || revision.Name == W.del) && revision.Attribute(W.id) is not null)
                    revision.SetAttributeValue(W.id, nextId());
        }
        bool InsertInRun(XElement run, int offsetInRun)
        {
            if (!IrReader.IsPlainTextRun(run)) return false;
            foreach (var text in run.Elements(W.t))
            {
                if (offsetInRun < text.Value.Length)
                {
                    InsertAtSourceLeaf(text, offsetInRun, text.Value.Length, new[] { marker }, nextId);
                    return true;
                }
                offsetInRun -= text.Value.Length;
            }
            return false;
        }
        bool end = originalView && (marker.Name == W.bookmarkEnd || marker.Name == W.commentRangeEnd ||
            marker.Element(W.commentReference) is not null);
        bool start = marker.Name == W.bookmarkStart || marker.Name == W.commentRangeStart;
        int seen = 0;
        foreach (var child in paragraph.Elements().Where(e => e.Name != W.pPr).ToList())
        {
            // An offset inside an earlier child that cannot be split goes after the markers already placed there, so
            // markers placed in order stay in order (issue #1812).
            if (offset < seen && ZeroWidthMarker(child))
                continue;
            int length = originalView ? OriginalTextLength(child) : child.Descendants(W.t).Sum(t => t.Value.Length);
            bool atBoundary = !end || length > 0;
            if (originalView && child.Name == W.ins)
            {
                // Enclose replacement copies, but keep a pure insertion immediately before/after the
                // range outside it. The original side of a replacement is the adjacent nonempty deletion.
                var adjacent = (end ? child.ElementsBeforeSelf().Reverse() : child.ElementsAfterSelf())
                    .FirstOrDefault(e => OriginalTextLength(e) > 0);
                atBoundary = end ? adjacent?.Name != W.del : adjacent?.Name == W.del;
            }
            if (offset < seen || (offset == seen && atBoundary))
            {
                child.AddBeforeSelf(marker);
                return;
            }
            if (originalView && offset < seen + length && child.Name == W.del)
            {
                if (!end)
                {
                    // A start inside deleted text goes before it, and before the replacement drawn just ahead of it.
                    (child.ElementsBeforeSelf().LastOrDefault() is { } before && before.Name == W.ins ? before : child).AddBeforeSelf(marker);
                    return;
                }
                // An interior position in deleted text has no accepted counterpart. Keep the range's
                // end after the deletion and any adjacent insertion belonging to that replacement.
                offset = seen + length;
            }
            if (offset < seen + length && (child.Name == W.hyperlink || child.Name == W.customXml ||
                child.Name == W.smartTag || child.Name == W.sdt))
            {
                InsertAtTextOffset(child.Name == W.sdt ? child.Element(W.sdtContent)! : child,
                    marker, offset - seen, originalView, nextId);
                return;
            }
            if (offset < seen + length && InsertInRun(child, offset - seen))
                return;
            // Inside an insertion's plain run, in the view that shows it: the insertion is split in two around the marker.
            if (!originalView && nextId is not null && offset < seen + length && child.Name == W.ins)
            {
                int inside = 0;
                foreach (var run in child.Elements().ToList())
                {
                    int runLength = run.Descendants(W.t).Sum(t => t.Value.Length);
                    bool between = offset - seen == inside && inside > 0;
                    if (between || offset - seen > inside && offset - seen < inside + runLength && InsertInRun(run, offset - seen - inside))
                    {
                        var second = new XElement(W.ins, child.Attributes());
                        Renumber(second);
                        if (between)
                            run.AddBeforeSelf(marker);
                        var moved = marker.ElementsAfterSelf().ToList();
                        foreach (var node in moved)
                            node.Remove();
                        second.Add(moved);
                        marker.Remove();
                        child.AddAfterSelf(marker, second);
                        return;
                    }
                    inside += runLength;
                }
            }
            // A child that cannot be split: a range's start goes before it and anything else after it, so the range
            // covers the child rather than coming out of order.
            if (start && seen < offset && offset < seen + length)
            {
                child.AddBeforeSelf(marker);
                return;
            }
            seen += length;
        }
        paragraph.Add(marker);
    }

    internal static HashSet<string> BodyBookmarkNames(IrDocument? source)
    {
        var names = new HashSet<string>();
        if (source == null)
            return names;
        foreach (var block in source.Body.Blocks)
        {
            var el = block.Source.Element;
            if (el == null)
                continue;
            foreach (var bk in el.DescendantsAndSelf(W.bookmarkStart))
                if ((string?)bk.Attribute(W.name) is { } n && n.Length > 0)
                    names.Add(n);
        }
        // A bookmark that starts between body blocks is no block's descendant (issue #1149).
        if (source.Body.Blocks.Select(b => b.Source.Element?.Parent).FirstOrDefault(p => p is not null) is { } body &&
            body.Name == W.body)
            foreach (var bk in body.Elements(W.bookmarkStart))
                if ((string?)bk.Attribute(W.name) is { } n && n.Length > 0)
                    names.Add(n);
        return names;
    }

    /// <summary>True iff the marker's nearest enclosing <c>w:p</c> has a TRACKED paragraph mark
    /// (<c>w:pPr/w:rPr/w:del</c> or <c>w:ins</c>) and every run in it is tracked too — i.e. it sits in a
    /// whole-block-bailed deleted/inserted paragraph, where a bare marker could not survive both accept and reject. A
    /// paragraph whose mark is tracked but whose text is kept untracked, as when two paragraphs are merged or one is
    /// split, is edited in place, and its bookmarks are reconciled as any other edited paragraph's (issue #1957). The
    /// field pass keeps reading the mark alone (<see cref="IsWholeBlockRevisedParagraph"/>).</summary>
    private static bool IsInWholeBlockRevisedParagraph(XElement marker) =>
        marker.Ancestors(W.p).FirstOrDefault() is { } p && IsReplacedWhole(p);

    /// <summary>True for a paragraph whose mark is tracked (<see cref="IsWholeBlockRevisedParagraph"/>) and whose runs
    /// are all tracked too: one view keeps all of it and the other none.</summary>
    private static bool IsReplacedWhole(XElement paragraph) =>
        IsWholeBlockRevisedParagraph(paragraph) && paragraph.Descendants(W.r).All(run => run.Ancestors().TakeWhile(a => a != paragraph)
            .Any(a => a.Name == W.ins || a.Name == W.del || a.Name == W.moveFrom || a.Name == W.moveTo));

    /// <summary>True for a paragraph emitted as one complete insertion/deletion (or whole move) rather than a
    /// fine token-level revision. Its field plumbing already has the same revision context as its carrier and
    /// must never be lifted bare by <see cref="NormalizeFields"/> — an instruction-only field has no result run
    /// from which that normalizer could infer its context.</summary>
    private static bool IsWholeBlockRevisedParagraph(XElement paragraph)
    {
        var mark = paragraph.Element(W.pPr)?.Element(W.rPr);
        return mark != null && (mark.Element(W.del) != null || mark.Element(W.ins) != null);
    }

    /// <summary>True iff the bookmark marker sits at the paragraph/body run level — its ancestors up to the
    /// enclosing <c>w:p</c>/<c>w:body</c> are only run-level wrappers (ins/del/hyperlink/sdt/smartTag/fldSimple).
    /// A bookmark reached through anything else (a math <c>m:oMath</c>, a <c>w:drawing</c>, a textbox) belongs to
    /// that opaque element and must NOT be removed or moved by the normalizer.</summary>
    private static bool IsRunLevelBookmark(XElement marker)
    {
        for (var a = marker.Parent; a != null; a = a.Parent)
        {
            if (a.Name == W.p || a.Name == W.body || a.Name == W.tc)
                return true;
            // A block w:customXml is a block stream like w:sdtContent; one inside a paragraph is opaque content.
            bool blockCustomXml = a.Name == W.customXml && !a.Ancestors(W.p).Any();
            if (a.Name != W.ins && a.Name != W.del && a.Name != W.hyperlink &&
                a.Name != W.sdt && a.Name != W.sdtContent && !blockCustomXml && a.Name != W.smartTag &&
                a.Name != W.fldSimple)
                return false;
        }
        return false;
    }

    /// <summary>True iff the run-level bookmark marker toggles with a revision: it sits in a <c>w:ins</c>/
    /// <c>w:del</c> (or move) wrapper, or in a paragraph inserted or deleted as a whole.</summary>
    private static bool IsTrackedBookmarkMarker(XElement marker) =>
        IsInWholeBlockRevisedParagraph(marker)
        || marker.Ancestors().TakeWhile(a => a.Name != W.p && a.Name != W.body && a.Name != W.tc)
            .Any(a => a.Name == W.ins || a.Name == W.del || a.Name == W.moveFrom || a.Name == W.moveTo);

    /// <summary>Remove a bookmark marker, dropping the empty <c>w:ins</c>/<c>w:del</c> wrapper that held only it.
    /// No-op if the marker (or its wrapper) was already detached by an earlier reconciliation step.</summary>
    private static void RemoveBookmarkMarker(XElement marker)
    {
        var parent = marker.Parent;
        if (parent == null)
            return;
        marker.Remove();
        if ((parent.Name == W.ins || parent.Name == W.del) && parent.Parent != null && !parent.Elements().Any())
            parent.Remove();
    }

    /// <summary>If the marker is the sole child of a <c>w:ins</c>/<c>w:del</c> wrapper, lift it OUT to a bare
    /// sibling (a start before the wrapper, an end after) so it survives BOTH accept and reject while keeping the
    /// bookmark wrapping the run content. Returns true if it moved.</summary>
    private static bool LiftBookmarkBare(XElement marker)
    {
        var parent = marker.Parent;
        if (parent == null || (parent.Name != W.ins && parent.Name != W.del) || parent.Parent == null)
            return false;
        marker.Remove();
        if (marker.Name == W.bookmarkEnd) parent.AddAfterSelf(marker);
        else parent.AddBeforeSelf(marker);
        if (!parent.Elements().Any())
            parent.Remove();
        return true;
    }

    // ----------------------------------------------------------------- field-context normalization

    /// <summary>
    /// Re-home each fldChar field's plumbing (the <c>w:r</c>s carrying <c>w:fldChar</c>/<c>w:instrText</c>) to the
    /// field's OWN revision context. Field plumbing is kept across edit boundaries (AlwaysKeep) so a field is
    /// never orphaned, but a boundary can leave a begin/separate/end or instruction run in the wrong wrapper —
    /// e.g. wrapped in <c>w:ins</c> when the text BEFORE the field was edited, which would make the field vanish
    /// on reject. The field's home context is read from its RESULT runs: an unchanged field (result bare) or a
    /// result-EDITED field (result split del/ins) → all plumbing BARE (survives accept AND reject); a wholly
    /// deleted/inserted field keeps its plumbing in <c>w:del</c>/<c>w:ins</c> (toggles with the field).
    /// </summary>
    private static void NormalizeFields(MainDocumentPart main)
    {
        // The body is not the only renderer that emits fine-grained field revisions: note and header/footer
        // scope diffs share the same token renderer. Normalize each live story root after all scopes have been
        // rebuilt, otherwise a field boundary in a header or footnote can still vanish on one revision view.
        var parts = new List<OpenXmlPart> { main };
        parts.AddRange(main.HeaderParts);
        parts.AddRange(main.FooterParts);
        if (main.FootnotesPart is not null)
            parts.Add(main.FootnotesPart);
        if (main.EndnotesPart is not null)
            parts.Add(main.EndnotesPart);

        foreach (var part in parts.Distinct())
        {
            var root = part.GetXDocument().Root;
            // Normalizing skips the paragraphs replaced whole that sharing reads, so it goes first: a paragraph sharing
            // folds is no longer replaced whole, and normalizing it would lift its tracked instruction change bare.
            if (root is not null && (NormalizeFieldsInRoot(root) | ShareReplacedFieldCharacters(root)))
                part.PutXDocument();
        }
    }

    /// <summary>Keep each field that spans paragraphs whole in the redline as stored when the paragraph opening it
    /// (<see cref="ShareReplacedFieldOpeners"/>) or the paragraph ending it (<see cref="ShareReplacedFieldEnds"/>) is
    /// replaced whole. A reader showing all markup lays the document out from this form.</summary>
    internal static bool ShareReplacedFieldCharacters(XElement root) => ShareReplacedFieldOpeners(root) | ShareReplacedFieldEnds(root);

    /// <summary>
    /// Keep one begin and one separate character for a field that spans paragraphs when the paragraph opening it is
    /// replaced whole (issue #1952). Its deleted copy and its inserted copy each start with the field's begin,
    /// instruction and separate characters while the field ends once, in a paragraph both documents share, so the
    /// redline as stored, which a reader showing all markup lays out, held a field that never ends: a table of contents
    /// whose first entry was reworded, or whose levels changed. The first copy now starts with the one begin and
    /// separate, untracked, and the second copy loses its own; an instruction both copies hold is untracked too, and a
    /// changed one stays tracked, old then new. A copy's text between them stays as it was. The two copies are paired only
    /// as siblings with nothing between them but paragraphs replaced whole, and those replaced the other way are moved
    /// before the first copy, so that only paragraphs replaced as the first is stand between and the view that drops
    /// the first copy drops all of it: accepting or rejecting removes the first copy's paragraph mark and its remaining
    /// characters run on into the second copy, ahead of that copy's text. When that leaves the second copy empty, the two
    /// are folded into one paragraph (<see cref="FoldReplacedCopies"/>), whose mark both views keep. They are shared only when the stored form has
    /// one begin too many (<see cref="DropsUnmatchedFieldCharacters"/>). A begin that does not start its paragraph is left as it is.
    /// Consolidate draws a copy for each reviewer who replaced the paragraph, after the original's deleted copy (issue #1956):
    /// each further copy standing side by side after the first or the second copy loses its opener too, the view keeping
    /// it finding the one opener run on into the first copy it keeps.
    /// </summary>
    private static bool ShareReplacedFieldOpeners(XElement root)
    {
        bool changed = false;
        foreach (var first in root.Descendants(W.p).ToList())
        {
            var kind = WholeBlockRevision(first);
            if (kind is null || first.Parent is not { } container || OpeningFieldRuns(first, kind) is null)
                continue;
            // The other copy: the first paragraph after it in their run of paragraphs replaced whole that is replaced the
            // other way and opens a field too. Paragraphs replaced the other way between them, as the copy of a title above
            // the contents reworded too (issue #1956), go before the first copy once the copies are shared: no view keeps
            // both, so neither sees them reordered. Every paragraph between the copies must hold nothing outside its own
            // revision, or what it holds outside would run on into the first copy in the view dropping it rather than into
            // the paragraph after; nor may it hold a field that opens or ends elsewhere. Otherwise the copies stay as they are.
            var other = kind == W.ins ? W.del : W.ins;
            if (ReplacedRunFrom(first).Skip(1).FirstOrDefault(p => WholeBlockRevision(p) == other && OpeningFieldRuns(p, other) is not null)
                is not { } second)
                continue;
            var between = first.ElementsAfterSelf().TakeWhile(e => e != second).ToList();
            if (between.Any(p => !OnlyItsRevision(p) || IrReader.UnmatchedFieldCharacterTypes(p.Descendants(W.fldChar)).Any()))
                continue;
            between = between.Where(e => WholeBlockRevision(e) == other).ToList();
            // The copies: the first and second, each with the copies that open a field right after it, as Consolidate draws
            // one per reviewer. Copies side by side are copies of one paragraph; the opener of another field further on in
            // the run, a table of figures right after the contents, is not one of them. The one opener holds the deleted
            // copy's instruction and the first inserted copy's that differs from it, if any; a copy with a third instruction,
            // as when two reviewers each changed it their own way, keeps its own opener.
            IEnumerable<XElement> SideBySide(XElement copy) =>
                ReplacedRunFrom(copy).TakeWhile(p => OpeningFieldRuns(p, WholeBlockRevision(p)!) is not null);
            var copies = SideBySide(first).Union(SideBySide(second)).Select(p => OpeningFieldRuns(p, WholeBlockRevision(p)!)!).ToList();
            var deleted = copies.First(runs => runs[0].Parent!.Name == W.del);
            var inserted = copies.Where(runs => runs[0].Parent!.Name == W.ins)
                .OrderBy(runs => Instruction(runs) == Instruction(deleted)).First();
            copies = copies.Where(runs => Instruction(runs) == Instruction(deleted) || Instruction(runs) == Instruction(inserted)).ToList();
            if (!DropsUnmatchedFieldCharacters(container, copies.Skip(1).Select(runs => runs[0])))
                continue;
            foreach (var paragraph in between)
            {
                paragraph.Remove();
                first.AddBeforeSelf(paragraph);
            }
            ShareFieldOpener(first, inserted, deleted, copies);
            // A paragraph holding only the opener, as when the field opens a paragraph of its own, leaves its second copy
            // empty: one paragraph then stands for both, rather than an empty one a reader keeps on Accept or Reject.
            if (!second.Elements().Any(e => e.Name != W.pPr))
                FoldReplacedCopies(first, second);
            changed = true;
        }
        return changed;
    }

    // A link or other inline wrapper can contain tracked runs. A bare range marker, however, survives
    // both views even though it has no runs, so moving a field character past it changes the range.
    private static bool OnlyRevisionContent(XElement e, XName revision) => e.Name == revision
        || ((e.Name == W.hyperlink || e.Name == W.smartTag || e.Name == W.customXml || e.Name == W.sdtContent)
            && e.Elements().All(child => OnlyRevisionContent(child, revision)))
        || (e.Name == W.sdt && e.Element(W.sdtContent) is { } content && OnlyRevisionContent(content, revision));

    private static bool OnlyItsRevision(XElement p) => WholeBlockRevision(p) is { } revision &&
        p.Elements().All(e => e.Name == W.pPr || OnlyRevisionContent(e, revision));

    /// <summary>
    /// Make the two copies of a paragraph replaced whole one paragraph whose mark is not tracked, holding the first copy's
    /// content and then the second's, each still tracked as it was (issues #1951, #1952). Accept All keeps the inserted copy's text
    /// and Reject All the deleted copy's, in one paragraph either way, as both documents have one there. The paragraph
    /// stands in the first copy's place, or with <paramref name="atSecond"/> in the second's (issue #1956). Returns false,
    /// changing nothing, unless <paramref name="second"/> follows <paramref name="first"/> as a sibling past only
    /// paragraphs replaced as the copy whose place it takes is, so that neither view sees them reordered, one copy is
    /// inserted and the other deleted, each of them and of the paragraphs between is a whole copy
    /// (<see cref="IsWholeCopy"/>), their properties are alike but for
    /// the mark's revision and a recorded list number, and every bookmark in each copy sits in the paragraph itself around
    /// all of its text, so that none of them moves within the text it marks or crosses a link's or a control's edge. With
    /// <paramref name="zipAtBookmarks"/>, the paragraph style may change and a bookmark may cover part of the text. The copies' content alternates
    /// between the bookmarks both hold (<see cref="ZipAtSharedBookmarks"/>), so each still covers its own text (issue #1957).
    /// </summary>
    private static bool FoldReplacedCopies(XElement first, XElement second, bool atSecond = false, bool zipAtBookmarks = false)
    {
        static bool IsText(XElement e) => (e.Name == W.t || e.Name == W.delText) && e.Value.Length > 0;
        static bool BookmarksAroundText(XElement paragraph)
        {
            var nodes = paragraph.Descendants().ToList();
            int firstText = nodes.FindIndex(IsText), lastText = nodes.FindLastIndex(IsText);
            // In the paragraph itself, perhaps in a revision of its own, not in a link or a content control in it: one
            // bookmark from the first copy's start to the second copy's end would cross that element's edge.
            bool InParagraph(XElement marker) => marker.Parent == paragraph ||
                (marker.Parent!.Name == W.ins || marker.Parent.Name == W.del) && marker.Parent.Parent == paragraph;
            return nodes.Select((e, i) => e.Name == W.bookmarkStart ? (firstText < 0 || i < firstText) && InParagraph(e)
                : e.Name != W.bookmarkEnd || i > lastText && InParagraph(e)).All(around => around);
        }
        // The paragraph's properties without its mark's insertion or deletion, or the number a list paragraph showed
        // (w:numberingChange), which the deleted copy of a numbered paragraph records and the inserted copy does not.
        static XElement Properties(XElement paragraph)
        {
            var pPr = new XElement(paragraph.Element(W.pPr) ?? new XElement(W.pPr));
            pPr.Element(W.rPr)?.Elements().Where(e => e.Name == W.ins || e.Name == W.del).Remove();
            pPr.Element(W.numPr)?.Elements(W.numberingChange).Remove();
            if (pPr.Element(W.rPr) is { HasElements: false, HasAttributes: false } rPr)
                rPr.Remove();
            return pPr;
        }
        if (WholeBlockRevision(first) is not { } kind || WholeBlockRevision(second) is not { } other || other == kind ||
            second.Parent != first.Parent || XNode.DocumentOrderComparer.Compare(first, second) > 0 ||
            !IsWholeCopy(first, kind) || !IsWholeCopy(second, other) ||
            first.ElementsAfterSelf().TakeWhile(e => e != second)
                .Any(e => e.Name != W.p || WholeBlockRevision(e) != (atSecond ? other : kind) || !IsWholeCopy(e, WholeBlockRevision(e)!)))
            return false;

        var original = Properties(kind == W.del ? first : second);
        var revised = Properties(kind == W.ins ? first : second);
        bool restyled = !IrHasher.SameMarkup(original, revised);
        if (restyled)
        {
            // A style change can share a paragraph mark. Leave section and mark changes
            // alone because a paragraph property snapshot cannot represent them.
            static bool StyleOnly(XElement properties) => !properties.HasAttributes && properties.Elements().All(e => e.Name == W.pStyle);
            if (!StyleOnly(original) || !StyleOnly(revised))
                return false;
            var insertion = (kind == W.ins ? first : second).Element(W.pPr)!.Element(W.rPr)!.Element(W.ins)!;
            revised.Add(new XElement(W.pPrChange, insertion.Attributes(), original));
        }
        var zipped = zipAtBookmarks ? ZipAtSharedBookmarks(first, second) : null;
        if (zipAtBookmarks ? zipped is null : !BookmarksAroundText(first) || !BookmarksAroundText(second))
            return false;
        var (into, from) = atSecond ? (second, first) : (first, second);
        var content = from.Elements().Where(e => e.Name != W.pPr).ToList();
        content.ForEach(e => e.Remove());
        if (zipped is not null)
        {
            into.Elements().Where(e => e.Name != W.pPr).Remove();
            into.Element(W.pPr)!.AddAfterSelf(zipped);
        }
        else if (atSecond)
            into.Element(W.pPr)!.AddAfterSelf(content);
        else
            into.Add(content);
        from.Remove();
        if (restyled)
        {
            into.Element(W.pPr)!.ReplaceWith(revised);
            return true;
        }
        var mark = into.Element(W.pPr)!.Element(W.rPr)!;
        mark.Elements().Where(e => e.Name == W.ins || e.Name == W.del).Remove();
        if (!mark.HasElements && !mark.HasAttributes)
            mark.Remove();
        if (into.Element(W.pPr) is { HasElements: false, HasAttributes: false } empty)
            empty.Remove();
        return true;
    }

    /// <summary>
    /// The content of <paramref name="first"/> and <paramref name="second"/>, two copies of a paragraph replaced whole,
    /// merged at the bookmark starts and ends both hold (issue #1957): the first copy's content before the first such
    /// marker, the second copy's before its own, the two markers, and so on to the end. Each view keeps one copy's content,
    /// in its order, so a bookmark both hold covers its own text in each. Null when a marker both hold sits in either copy
    /// in different containers, or the two hold such markers in different orders. The copies
    /// of one bookmark share an id, as the inputs' ids were aligned (<see cref="Internal.BookmarkIds.AlignIds"/>).
    /// </summary>
    private static List<XElement>? ZipAtSharedBookmarks(XElement first, XElement second)
    {
        static string Key(XElement marker) => marker.Name.LocalName + ":" + (string?)marker.Attribute(W.id);
        static IEnumerable<XElement> Markers(XElement paragraph) =>
            paragraph.Descendants().Where(e => e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd);
        // A bookmark marker directly in the paragraph, alone or in a revision of its own.
        static XElement? Marker(XElement child) =>
            (child.Name == W.ins || child.Name == W.del) && child.Elements().Count() == 1 ? Marker(child.Elements().Single())
            : child.Name == W.bookmarkStart || child.Name == W.bookmarkEnd ? child : null;
        // Two copies of the same link can share its shell. Keep each side's tracked
        // runs inside it so neither bookmark crosses a hyperlink boundary.
        static XElement? OnlyLink(XElement p) => p.Elements().Count(e => e.Name != W.pPr) == 1 ? p.Element(W.hyperlink) : null;
        if (first.Name == W.p && OnlyLink(first) is { } aLink && OnlyLink(second) is { } bLink &&
            IrHasher.SameMarkup(new XElement(W.hyperlink, aLink.Attributes()), new XElement(W.hyperlink, bLink.Attributes())) &&
            ZipAtSharedBookmarks(aLink, bLink) is { } children)
        {
            children.ForEach(child => child.Remove());
            aLink.Add(children);
            return [aLink];
        }
        // A whole control has a pair of range markers across each edge. If the
        // control itself is unchanged, keep one shell without either pair.
        static XElement? OnlyControl(XElement p)
        {
            if (p.Elements().Where(e => e.Name != W.pPr).ToList() is not [var before, var control, var after] ||
                control.Name != W.sdt || control.Element(W.sdtContent) is not { } content ||
                content.Elements().ToList() is not [var open, .., var close])
                return null;
            bool deleted = WholeBlockRevision(p) == W.del;
            var start = deleted ? W.customXmlDelRangeStart : W.customXmlInsRangeStart;
            var end = deleted ? W.customXmlDelRangeEnd : W.customXmlInsRangeEnd;
            bool Pair(XElement a, XElement b) => a.Name == start && b.Name == end &&
                a.Attribute(W.id) is { } id && id.Value == (string?)b.Attribute(W.id);
            return Pair(before, open) && Pair(close, after) ? content : null;
        }
        static XElement Shell(XElement content) =>
            new(W.sdt, content.Parent!.Attributes(), content.Parent.Elements().Where(e => e != content));
        if (first.Name == W.p && OnlyControl(first) is { } aContent && OnlyControl(second) is { } bContent &&
            IrHasher.SameMarkup(Shell(aContent), Shell(bContent)) &&
            ZipAtSharedBookmarks(aContent, bContent) is { } merged)
        {
            var edges = new[] { aContent, bContent }.SelectMany(c => new[] { c.Elements().First(), c.Elements().Last() }).ToHashSet();
            merged.RemoveAll(edges.Contains);
            merged.ForEach(child => child.Remove());
            aContent.ReplaceNodes(merged);
            return [aContent.Parent!];
        }
        var shared = Markers(first).Select(Key).Intersect(Markers(second).Select(Key)).ToHashSet();
        List<(List<XElement> Gap, XElement? Marker)>? Split(XElement paragraph)
        {
            var parts = new List<(List<XElement> Gap, XElement? Marker)>();
            var gap = new List<XElement>();
            foreach (var child in paragraph.Elements().Where(e => e.Name != W.pPr))
                if (Marker(child) is { } marker && shared.Contains(Key(marker)))
                {
                    parts.Add((gap, child));
                    gap = new List<XElement>();
                }
                else
                    gap.Add(child);
            parts.Add((gap, null));
            return parts.Count - 1 == shared.Count ? parts : null;
        }
        if (Split(first) is not { } a || Split(second) is not { } b ||
            !a.Select(part => part.Marker is null ? null : Key(Marker(part.Marker)!))
                .SequenceEqual(b.Select(part => part.Marker is null ? null : Key(Marker(part.Marker)!))))
            return null;
        // Interleaving inside a field would put the other copy's text into its
        // result. Share only matching openers for one field spanning paragraphs.
        static bool Opens(List<XElement> gap) =>
            IrReader.UnmatchedFieldCharacterTypes(gap.SelectMany(e => e.Descendants(W.fldChar))).Contains("begin");
        foreach (var (left, right) in a.Zip(b))
        {
            if (!Opens(left.Gap) && !Opens(right.Gap))
                continue;
            if (first.Name != W.p || first.Parent is not { } container ||
                first.Descendants(W.fldChar).Count() != 2 || second.Descendants(W.fldChar).Count() != 2 ||
                OpeningFieldRuns(first, WholeBlockRevision(first)!, left.Gap) is not { } x ||
                OpeningFieldRuns(second, WholeBlockRevision(second)!, right.Gap) is not { } y ||
                Instruction(x) != Instruction(y) || !DropsUnmatchedFieldCharacters(container, [y[0]]) ||
                x[^1].Element(W.fldChar)!.ElementsAfterSelf().Any() || y[^1].Element(W.fldChar)!.ElementsAfterSelf().Any())
                return null;
            left.Gap.RemoveRange(0, x.Count);
            right.Gap.RemoveRange(0, y.Count);
            left.Gap.InsertRange(0, x[0].Parent!.Name == W.ins ? x : y);
        }
        return a.Zip(b).SelectMany(pair => pair.First.Gap.Concat(pair.Second.Gap)
            .Concat(new[] { pair.First.Marker, pair.Second.Marker }.OfType<XElement>())).ToList();
    }

    /// <summary>Whether removing the field characters of <paramref name="runs"/> lowers the number of characters that
    /// walking <paramref name="container"/>'s stored field characters leaves unmatched (a begin no end closes, an end that
    /// closes no field) by exactly as many as it removes: by count, each removed character is one too many. When each
    /// copy's field also ends or opens in its own copy, as when the field's first and last paragraphs are both replaced,
    /// or another field replaces this one, the stored form is already whole, and removing one would leave an end without
    /// its begin (issue #1952). A field left unmatched elsewhere in the container stays as it was and does not stand in
    /// the way. The count cannot tell which of several like characters is the surplus one, so callers pass only the
    /// characters of copies of one paragraph, side by side in a run of paragraphs replaced whole.</summary>
    private static bool DropsUnmatchedFieldCharacters(XElement container, IEnumerable<XElement> runs)
    {
        var dropped = runs.Select(run => run.Element(W.fldChar)!).ToHashSet();
        int Unmatched(IEnumerable<XElement> fieldCharacters) => IrReader.UnmatchedFieldCharacterTypes(fieldCharacters).Count();
        var all = container.Descendants(W.fldChar).ToList();
        return dropped.Count > 0 && Unmatched(all) - Unmatched(all.Where(f => !dropped.Contains(f))) == dropped.Count;
    }

    /// <summary>Put one begin and one separate character at the start of <paramref name="first"/>, the copy that comes
    /// first, in place of the opening runs of every copy, <paramref name="copies"/>, among them the inserted copy's
    /// <paramref name="inserted"/> and the deleted copy's <paramref name="deleted"/>, whose instructions it keeps
    /// (see <see cref="ShareReplacedFieldOpeners"/>).</summary>
    private static void ShareFieldOpener(XElement first, List<XElement> inserted, List<XElement> deleted, List<List<XElement>> copies)
    {
        var opener = new List<XElement> { new(inserted[0]) };
        if (Instruction(inserted) == Instruction(deleted))
            opener.AddRange(inserted[1..^1].Select(run => new XElement(run)));
        else
            opener.AddRange(deleted[1..^1].Concat(inserted[1..^1]).Select(run => new XElement(run.Parent!)));
        // A separator may share its run with the first part of the result. Share just the
        // separator and leave the result in its own revision, or Reject All gets the new text.
        var separator = new XElement(inserted[^1]);
        separator.Element(W.fldChar)!.ElementsAfterSelf().Remove();
        opener.Add(separator);
        foreach (var run in copies.SelectMany(runs => runs))
        {
            if (run.Element(W.fldChar) is { } field && field.ElementsAfterSelf().Any())
                field.Remove();
            else
                run.Parent!.Remove();
        }
        if (first.Element(W.pPr) is { } pPr)
            pPr.AddAfterSelf(opener);
        else
            first.AddFirst(opener);
    }

    /// <summary>The instruction a copy's opening runs (<see cref="OpeningFieldRuns"/>) hold between its begin and its separator.</summary>
    private static string Instruction(List<XElement> openingRuns) => string.Concat(openingRuns[1..^1].Select(run => run.Value));

    /// <summary><paramref name="paragraph"/> and the siblings after it up to the first that is not a paragraph replaced whole.</summary>
    private static IEnumerable<XElement> ReplacedRunFrom(XElement paragraph) =>
        paragraph.ElementsAfterSelf().TakeWhile(e => e.Name == W.p && WholeBlockRevision(e) is not null).Prepend(paragraph);

    /// <summary>
    /// Keep one end character for a field that spans paragraphs when the paragraph ending it is replaced (issue #1956),
    /// the closing side of <see cref="ShareReplacedFieldOpeners"/>. Its deleted copy and its inserted copy each end with
    /// the field's end while the field begins once, in a paragraph both documents share, so the redline as stored held two
    /// ends for one begin: a table of contents ending in its last entry, that entry reworded. An end cannot be shared as a
    /// begin is, untracked in one copy: the view that drops that copy would carry it on to the start of the paragraph after.
    /// <para>So two copies drawn as paragraphs replaced whole are first folded into one paragraph
    /// (<see cref="FoldReplacedCopies"/>), whose mark both views keep: the last copy of each kind in their run of paragraphs
    /// replaced whole, the one that ends the field in the view keeping that kind. They meet in the earlier one's place when
    /// the paragraphs between them are replaced as it is, else in the later one's. Any other copy, as Consolidate draws one
    /// for each reviewer who replaced the paragraph, loses its end, provided only copies stand between it and the folded
    /// one; otherwise the copies stay as they are. Copies that cannot be folded (their properties differ, their bookmarks
    /// do not sit around their text, or a paragraph among them holds text its tracked mark does not cover) each keep their
    /// end, as no two paragraphs can share one end that both views keep in its place.</para>
    /// <para>Then a paragraph whose mark both views keep and that ends with one copy's end, the other copy's end met before
    /// it with nothing between it and the paragraph's end that its own view keeps, holds one untracked end at its end
    /// instead of the two. Besides a folded paragraph, that is how the last paragraph of a table cell or of the body is
    /// drawn when it is replaced, since its mark cannot be.</para>
    /// <para>Either step is taken only when the stored form holds the ends it removes too many
    /// (<see cref="DropsUnmatchedFieldCharacters"/>).</para>
    /// </summary>
    private static bool ShareReplacedFieldEnds(XElement root)
    {
        bool changed = false;
        var seen = new HashSet<XElement>();
        foreach (var start in root.Descendants(W.p).Where(p => WholeBlockRevision(p) is not null).ToList())
        {
            // Document order meets each run of paragraphs replaced whole at its start.
            if (seen.Contains(start))
                continue;
            var run = ReplacedRunFrom(start).ToList();
            seen.UnionWith(run);
            // A table of figures can follow a TOC in the same run of replacements.
            // Ignore ends whose matching begin is also in this side of the run.
            var copies = new List<XElement>();
            var depth = new Dictionary<XName, int>();
            foreach (var paragraph in run)
            {
                var side = WholeBlockRevision(paragraph)!;
                int open = depth.GetValueOrDefault(side);
                foreach (var type in IrReader.UnmatchedFieldCharacterTypes(paragraph.Descendants(W.fldChar)))
                {
                    if (type == "begin")
                        open++;
                    else if (type == "end" && open > 0)
                        open--;
                    else if (type == "end" && ClosingFieldRun(paragraph) is not null && !copies.Contains(paragraph))
                        copies.Add(paragraph);
                }
                depth[side] = open;
            }
            var inserted = copies.LastOrDefault(p => WholeBlockRevision(p) == W.ins);
            var deleted = copies.LastOrDefault(p => WholeBlockRevision(p) == W.del);
            if (inserted is null || deleted is null || start.Parent is not { } container)
                continue;
            var (earlier, later) = XNode.DocumentOrderComparer.Compare(inserted, deleted) < 0 ? (inserted, deleted) : (deleted, inserted);
            var between = earlier.ElementsAfterSelf().TakeWhile(e => e != later).ToList();
            // Folding must not carry a range boundary into a different paragraph in either view.
            if (copies.Any(p => !OnlyItsRevision(p)))
                continue;
            // A deleted mark can join the inserted start of the following
            // paragraph to a deleted entry. Return just those runs to that
            // paragraph before folding the last entry, so their order is fixed.
            var following = later.ElementsAfterSelf().FirstOrDefault();
            var joined = new List<XElement>();
            if (between.Any(p => !OnlyItsRevision(p)))
            {
                if (between.Count != 1 || WholeBlockRevision(between[0]) != W.del || later != deleted ||
                    following?.Name != W.p || WholeBlockRevision(following) is not null ||
                    !following.Elements(W.del).Any())
                    continue;
                joined = between[0].Elements(W.ins).ToList();
                if (joined.Count == 0 || joined.Any(e => e.Descendants().Any(child =>
                        child.Name != W.r && child.Name != W.t && child.Name != W.rPr)) ||
                    between[0].Elements().Any(e => e.Name != W.pPr && e.Name != W.ins && !OnlyRevisionContent(e, W.del)))
                    continue;
            }
            var atLater = between.Count > 0 && between.All(e => WholeBlockRevision(e) == WholeBlockRevision(later));
            var folded = atLater ? later : earlier;
            // Another copy gives up its end only when nothing but copies stands between it and the folded one: a paragraph
            // a reviewer added after the contents, between two reviewers' copies, would otherwise fall inside the field.
            var others = copies.Where(p => p != inserted && p != deleted).ToList();
            if (others.Any(p => p.ElementsAfterSelf().TakeWhile(e => e != folded).Any(e => !copies.Contains(e))))
                continue;
            var otherEnds = others.Select(p => ClosingFieldRun(p)!).ToList();
            var firstEnd = ClosingFieldRun(earlier)!.Parent!;
            var lastEnd = ClosingFieldRun(later)!.Parent!;
            var trailing = firstEnd.ElementsAfterSelf().ToList();
            if (!DropsUnmatchedFieldCharacters(container, copies.Where(p => p != folded).Select(p => ClosingFieldRun(p)!)))
                continue;
            if (joined.Count > 0)
            {
                // The deletion is invisible on acceptance. Moving these insertions
                // past it is safe even if the paragraph properties prevent a fold.
                joined.ForEach(e => e.Remove());
                if (following!.Element(W.pPr) is { } properties)
                    properties.AddAfterSelf(joined);
                else
                    following.AddFirst(joined);
                changed = true;
            }
            if (!FoldReplacedCopies(earlier, later, atLater))
                continue;
            // Both copies can have tracked text after the end. Keep those runs
            // outside the field in both views, in their original relative order.
            if (trailing.Count > 0 || lastEnd.ElementsAfterSelf().Any())
            {
                trailing.ForEach(e => e.Remove());
                var end = new XElement((firstEnd.Name == W.ins ? firstEnd : lastEnd).Element(W.r)!);
                firstEnd.Remove();
                lastEnd.ReplaceWith(new object[] { end, trailing });
            }
            otherEnds.ForEach(run => run.Parent!.Remove());
            changed = true;
        }
        foreach (var paragraph in root.Descendants(W.p))
        {
            var lastWrapper = paragraph.Elements().LastOrDefault(e => e.Name != W.bookmarkEnd && e.Name != W.commentRangeEnd);
            if (WholeBlockRevision(paragraph) is not null || TrackedFieldEnd(lastWrapper) is not { } last ||
                paragraph.Parent is not { } container)
                continue;
            var kept = last.Parent!.Name;
            var other = kept == W.ins ? W.del : W.ins;
            var first = TrackedFieldEndsBefore(paragraph, last.Parent!).FirstOrDefault(run => run.Parent!.Name == other);
            if (first is null || !OnlyRevisionAfter(first.Parent!, last.Parent!, kept) ||
                !DropsUnmatchedFieldCharacters(container, [first]))
                continue;
            var end = new XElement(kept == W.ins ? last : first);
            first.Parent!.Remove();
            last.Parent!.ReplaceWith(end);
            changed = true;
        }
        return changed;
    }

    /// <summary>The run that ends a copy of a paragraph replaced whole (<see cref="IsWholeCopy"/>) with the end
    /// character of a field begun in an earlier paragraph (<see cref="TrackedFieldEnd"/>), or null.</summary>
    private static XElement? ClosingFieldRun(XElement paragraph)
    {
        var lastField = paragraph.Elements().LastOrDefault(e => e.Descendants(W.fldChar).Any());
        if (WholeBlockRevision(paragraph) is not { } revision || TrackedFieldEnd(lastField) is not { } run ||
            run.Parent!.Name != revision || !IsWholeCopy(paragraph, revision))
            return null;
        // Its own field ends here, opened in an earlier paragraph: one end more than begins, the fields nested in it closed.
        var types = paragraph.Descendants(W.fldChar).Select(f => (string?)f.Attribute(W.fldCharType)).ToList();
        return types.Count(t => t == "end") > types.Count(t => t == "begin") ? run : null;
    }

    /// <summary>Whether every run of <paramref name="paragraph"/> is in <paramref name="revision"/>, the one its mark
    /// carries: a copy of a paragraph replaced whole. A paragraph whose tracked mark joins it to the next one, text
    /// inserted in it being kept there, is not one; folding it would move that text into another paragraph on Accept or
    /// Reject. A run holding only field characters or an instruction may stand outside the revision: that is the opener
    /// a first copy shares (<see cref="ShareFieldOpener"/>).</summary>
    private static bool IsWholeCopy(XElement paragraph, XName revision) =>
        paragraph.Descendants(W.r).All(r => r.Ancestors().TakeWhile(a => a != paragraph).Any(a => a.Name == revision) ||
            r.Elements().Where(e => e.Name != W.rPr).All(e => e.Name == W.fldChar || e.Name == W.instrText || e.Name == W.delInstrText));

    /// <summary>The run in <paramref name="wrapper"/>, a <c>w:ins</c> or <c>w:del</c>, when that run is all it holds and
    /// holds only a field's end character; null otherwise.</summary>
    private static XElement? TrackedFieldEnd(XElement? wrapper)
    {
        if (wrapper is null || (wrapper.Name != W.ins && wrapper.Name != W.del) || wrapper.Elements().Count() != 1 ||
            wrapper.Element(W.r) is not { } run)
            return null;
        var content = run.Elements().Where(e => e.Name != W.rPr).ToList();
        return content.Count == 1 && content[0].Name == W.fldChar && (string?)content[0].Attribute(W.fldCharType) == "end" ? run : null;
    }

    /// <summary>The tracked end characters (<see cref="TrackedFieldEnd"/>) standing in <paramref name="paragraph"/> before
    /// its last element, then in the paragraphs replaced whole right before it, nearest first.</summary>
    private static IEnumerable<XElement> TrackedFieldEndsBefore(XElement paragraph, XElement last) =>
        paragraph.ElementsBeforeSelf().Reverse().TakeWhile(e => e.Name == W.p && WholeBlockRevision(e) is not null)
            .Prepend(paragraph)
            .SelectMany(p => (p == paragraph ? last.ElementsBeforeSelf() : p.Elements()).Reverse())
            .Select(TrackedFieldEnd).OfType<XElement>();

    /// <summary>Whether all content after <paramref name="wrapper"/> up to the end of <paramref name="paragraph"/>, and every
    /// paragraph mark between, is in <paramref name="revision"/>: the view that drops that revision keeps nothing between
    /// them, so the end in <paramref name="wrapper"/> may as well stand at the paragraph's end.</summary>
    private static bool OnlyRevisionAfter(XElement wrapper, XElement last, XName revision)
    {
        var paragraph = last.Parent!;
        var current = wrapper.Parent!;
        var rest = wrapper.ElementsAfterSelf();
        while (rest.TakeWhile(e => e != last).All(e => e.Name == W.pPr || OnlyRevisionContent(e, revision)))
        {
            if (current == paragraph)
                return true;
            if (WholeBlockRevision(current) != revision || current.ElementsAfterSelf().FirstOrDefault() is not { } next || next.Name != W.p)
                return false;
            current = next;
            rest = next.Elements();
        }
        return false;
    }

    /// <summary>The insertion (<c>w:ins</c>) or deletion (<c>w:del</c>) that a paragraph replaced whole carries on its
    /// paragraph mark, or null.</summary>
    private static XName? WholeBlockRevision(XElement paragraph) =>
        paragraph.Element(W.pPr)?.Element(W.rPr)?.Elements().FirstOrDefault(e => e.Name == W.ins || e.Name == W.del)?.Name;

    /// <summary>The runs <paramref name="paragraph"/> starts with that open a field ending in a later paragraph: its
    /// begin and instruction runs, then a separator possibly followed by result content in the same run.
    /// Each run is in its own <paramref name="revision"/>
    /// (<c>w:ins</c> or <c>w:del</c>), as a paragraph replaced whole is drawn. Null for any other start.</summary>
    private static List<XElement>? OpeningFieldRuns(XElement paragraph, XName revision, IEnumerable<XElement>? children = null)
    {
        var runs = new List<XElement>();
        foreach (var child in children ?? paragraph.Elements().Where(e => e.Name != W.pPr))
        {
            if (child.Name != revision || child.Elements().Count() != 1 || child.Element(W.r) is not { } run)
                return null;
            var content = run.Elements().Where(e => e.Name != W.rPr).ToList();
            if (content.Count == 0)
                return null;
            var type = content[0].Name == W.fldChar ? (string?)content[0].Attribute(W.fldCharType) : null;
            if (runs.Count == 0 ? type != "begin" || content.Count != 1
                : type != "separate" && !content.All(e => e.Name == W.instrText || e.Name == W.delInstrText))
                return null;
            runs.Add(run);
            if (type == "separate")
            {
                // Its own field stays open past the paragraph: one begin more than ends, the fields nested in it closed.
                var types = paragraph.Descendants(W.fldChar).Select(f => (string?)f.Attribute(W.fldCharType)).ToList();
                return types.Count(t => t == "begin") > types.Count(t => t == "end") ? runs : null;
            }
        }
        return null;
    }

    internal static readonly XName FieldCodeChangeMark = XNamespace.Get("urn:docxodus:redline:field-code-change") + "tracked";

    internal static bool NormalizeFieldsInRoot(XElement root)
    {
        static bool IsBareRun(XElement r) => !r.Ancestors().Any(a => a.Name == W.ins || a.Name == W.del);

        // Keep deliberate instruction edits even when the displayed result is unchanged.
        var deliberate = root.Descendants().Where(e => e.Attribute(FieldCodeChangeMark) is not null).ToHashSet();
        foreach (var wrapper in deliberate)
            wrapper.Attribute(FieldCodeChangeMark)!.Remove();
        bool changed = deliberate.Count > 0;
        foreach (var p in root.Descendants(W.p))
        {
            // A whole paired paragraph is already a complete w:del/w:ins carrier. Do not infer field context
            // from its result runs: instruction-only and empty-result fields have none, and lifting their begin /
            // instruction / end plumbing bare would make BOTH codes survive Accept and Reject.
            if (IsWholeBlockRevisedParagraph(p))
                continue;

            // Walk this paragraph's runs in document order, grouping each top-level fldChar field (begin..end)
            // into its plumbing runs (fldChar / instrText) and result runs (the visible display between separate
            // and end). Nested fields fold into the enclosing one (their plumbing is still field plumbing).
            var fields = new List<(List<XElement> Plumbing, List<XElement> Result)>();
            (List<XElement> Plumbing, List<XElement> Result)? cur = null;
            int depth = 0;
            bool afterSeparate = false;
            foreach (var r in p.Descendants(W.r))
            {
                var fc = r.Element(W.fldChar);
                var ty = fc != null ? (string?)fc.Attribute(W.fldCharType) : null;
                bool hasInstr = r.Element(W.instrText) != null || r.Element(W.delInstrText) != null;
                if (ty == "begin")
                {
                    if (depth == 0) { cur = (new(), new()); fields.Add(cur.Value); afterSeparate = false; }
                    depth++;
                    cur?.Plumbing.Add(r);
                }
                else if (ty == "separate")
                {
                    if (depth >= 1) { cur?.Plumbing.Add(r); if (depth == 1) afterSeparate = true; }
                }
                else if (ty == "end")
                {
                    // An end with no begin before it in the paragraph closes a field opened in an earlier one
                    // (IrReader.UnmatchedFieldCharacters): it belongs to no field grouped here, and a field after
                    // it in the paragraph still opens at depth 0 (issue #1166).
                    if (depth == 0)
                        continue;
                    cur?.Plumbing.Add(r);
                    depth--;
                    if (depth == 0) { cur = null; afterSeparate = false; }
                }
                else if (depth >= 1)
                {
                    if (hasInstr || !afterSeparate) cur?.Plumbing.Add(r);   // instruction / pre-separate plumbing
                    else cur?.Result.Add(r);                                // the visible field result
                }
            }

            foreach (var (plumbing, result) in fields)
            {
                // Home context from the result: del-only → del, ins-only → ins, else (bare or result-edited) → bare.
                bool anyResultDel = result.Any(r => r.Ancestors(W.del).Any());
                bool anyResultIns = result.Any(r => r.Ancestors(W.ins).Any());
                bool anyResultBare = result.Any(IsBareRun);
                bool toBare = anyResultBare || !(anyResultDel ^ anyResultIns); // bare, no result, or mixed → bare
                // A field with no result (an index entry, a TC field) whose characters all sit in one deletion or
                // all in one insertion is that revision's field (the input's own tracked change, kept by
                // PreserveInputRevisions): lifting it would keep it in the view that dropped it.
                if (result.Count == 0 &&
                    (plumbing.All(r => r.Ancestors(W.del).Any()) || plumbing.All(r => r.Ancestors(W.ins).Any())))
                    toBare = false;
                if (!toBare)
                    continue; // wholly deleted/inserted field: plumbing already toggles with it
                foreach (var pr in plumbing)
                    if (!IsBareRun(pr) && !deliberate.Contains(pr.Parent!) && LiftRunBare(pr))
                        changed = true;
            }
        }

        return changed;
    }

    /// <summary>Lift a run out of its sole-child <c>w:ins</c>/<c>w:del</c> wrapper to bare. A run lifted out of a
    /// deletion is no longer deleted, so its <c>w:delText</c>/<c>w:delInstrText</c> revert to
    /// <c>w:t</c>/<c>w:instrText</c>. Returns true if it moved.</summary>
    private static bool LiftRunBare(XElement run)
    {
        var w = run.Parent;
        if (w == null || (w.Name != W.ins && w.Name != W.del) || w.Parent == null)
            return false;
        if (w.Name == W.del)
        {
            foreach (var dt in run.DescendantsAndSelf(W.delText).ToList()) dt.Name = W.t;
            foreach (var di in run.DescendantsAndSelf(W.delInstrText).ToList()) di.Name = W.instrText;
        }
        run.Remove();
        w.AddBeforeSelf(run);
        if (!w.Elements().Any())
            w.Remove();
        return true;
    }

    // ----------------------------------------------------------------- native move markup

    /// <summary>The move name a relocated token span (<see cref="IrTokenOp.RelocationGroupId"/>, issue #888) is
    /// drawn under, or null when it is drawn as a plain deletion or insertion: move reporting off, or a
    /// Consolidate render.</summary>
    private static string? RelocatedSpanName(IrTokenOp op, RenderState state) =>
        op.RelocationGroupId is { } relocation && state.Settings.RenderMoves && !state.IsComposite
            ? state.MoveName(relocation)
            : null;

    /// <summary>A relocated whole-block delete or insert (<see cref="IrEditOp.RelocationGroupId"/>) seen as
    /// the move half it is, or null when it is drawn as a plain delete or insert: move reporting off, or a
    /// Consolidate render (whose scripts never carry relocations).</summary>
    private static IrEditOp? DrawsRelocation(IrEditOp op, RenderState state) =>
        op.RelocationGroupId is { } relocation && state.Settings.RenderMoves && !state.IsComposite
            ? op with { MoveGroupId = relocation, IsMoveSource = op.Kind == IrEditOpKind.DeleteBlock }
            : null;

    /// <summary>
    /// Emit the SOURCE half of a move: the LEFT paragraph with its moved text wrapped in <c>w:moveFrom</c> inside
    /// move ranges named for the group (<see cref="MarkMoveHalf"/>) and the paragraph mark marked deleted. Accept
    /// removes the moved-from content (it relocated); reject restores it.
    /// </summary>
    private static void EmitMoveSource(IrEditOp op, RenderState state, List<XElement> sink)
    {
        var src = SourceElement(op.LeftAnchor, state.Left);
        if (src?.Name == W.tbl && op.MoveGroupId is { } tableGid)
        {
            EmitTableMove(src, isFrom: true, state.MoveName(tableGid), state, sink);
            return;
        }
        if (src == null || src.Name != W.p || op.MoveGroupId is not { } gid)
        {
            // Defensive fallback: a non-paragraph or group-less move source degrades to a whole-block delete.
            EmitWholeBlock(op.LeftAnchor, state.Left, state, sink, RevKind.Del, fromRight: false);
            return;
        }
        var para = StripUnids(new XElement(src));
        if (ResolveBlock(op.LeftAnchor, state.Left) is IrParagraph movedParagraph &&
            movedParagraph.List is not null &&
            !string.IsNullOrEmpty(movedParagraph.ResolvedListMarker))
        {
            StampOriginalNumberingMarker(
                para, movedParagraph.List, movedParagraph.ResolvedListMarker, state);
        }
        MarkMoveHalf(para, gid, isFrom: true, state);
        sink.Add(para);
    }

    /// <summary>
    /// Emit the DESTINATION half of a move: the RIGHT paragraph with its moved text wrapped in <c>w:moveTo</c>
    /// inside move ranges named for the group (<see cref="MarkMoveHalf"/>) and the paragraph mark marked
    /// inserted.
    /// </summary>
    private static void EmitMoveDestination(IrEditOp op, RenderState state, List<XElement> sink)
    {
        var src = SourceElement(op.RightAnchor, state.RightSource);
        if (src?.Name == W.tbl && op.MoveGroupId is { } tableGid)
        {
            EmitTableMove(src, isFrom: false, state.MoveName(tableGid), state, sink);
            return;
        }
        if (src == null || src.Name != W.p || op.MoveGroupId is not { } gid)
        {
            EmitWholeBlock(op.RightAnchor, state.RightSource, state, sink, RevKind.Ins, fromRight: true);
            return;
        }
        var dest = StripUnids(new XElement(src));
        state.RegisterMediaReferences(dest);
        BindChangedDefaultParagraphStyle(dest, state);
        MarkMoveHalf(dest, gid, isFrom: false, state);
        sink.Add(dest);
    }

    /// <summary>
    /// Mark the run content of one half of a moved paragraph. A moved-and-edited paragraph is redrawn from its
    /// pair's token diff (<see cref="EditedMoveContent"/>); any other moved paragraph is moved whole, under one
    /// range.
    /// </summary>
    private static void MarkMoveHalf(XElement para, int gid, bool isFrom, RenderState state)
    {
        var kind = isFrom ? RevKind.MoveFrom : RevKind.MoveTo;
        if (EditedMoveContent(gid, isFrom, state) is { } content)
        {
            para.Elements().Where(e => e.Name != W.pPr).Remove();
            para.Add(content);
            MarkParagraphMark(para, kind, state);
            return;
        }
        MarkWholeParagraphAs(para, kind, state);
        BracketParagraphWithMoveRange(para, isFrom, state.MoveName(gid), state);
    }

    /// <summary>
    /// The run content of one half of a moved-and-edited paragraph (issue #1716), or null when the move is not
    /// one or a half cannot be resolved, which moves the paragraph whole. Both halves walk the pair's token diff
    /// as an in-place edit is drawn. The text the two sides share is the moved text: each stretch of it between
    /// two edits is wrapped <c>w:moveFrom</c>/<c>w:moveTo</c> in a move range of its own, all under the group's
    /// one <c>w:name</c>. The edits are ordinary revisions outside every range: the removed text is deleted at
    /// the source and the added text inserted at the destination. A format change is the destination run's
    /// <c>w:rPrChange</c>.
    /// <para>The two halves therefore hold the same moved text, in the same ranges. Word rejects a move by
    /// carrying each destination range's moved text back to the source range it pairs with in order, and
    /// ignores what <c>w:moveFrom</c> holds: halves holding the complete old and new paragraphs rejected to the
    /// revised wording and formatting.</para>
    /// </summary>
    private static List<XElement>? EditedMoveContent(int gid, bool isFrom, RenderState state)
    {
        if (state.EditedMoveHalf(gid, source: true)?.LeftAnchor is not { } leftAnchor ||
            state.EditedMoveHalf(gid, source: false) is not { RightAnchor: { } rightAnchor, TokenDiff: { } diff } ||
            SourceElement(leftAnchor, state.Left) is not { } leftPara || leftPara.Name != W.p ||
            SourceElement(rightAnchor, state.RightSource) is not { } rightPara || rightPara.Name != W.p)
            return null;

        var leftRuns = new SourceRunModel(leftPara);
        var rightRuns = new SourceRunModel(rightPara);
        var leftTokens = ParagraphRenderTokens(leftAnchor, state.Left, state.Settings);
        var rightTokens = ParagraphRenderTokens(rightAnchor, state.RightSource, state.Settings);
        var shaped = CoalesceTokenOpsWordShaped(
            diff.Ops, leftTokens, rightTokens, state.Settings.FormatComparison, leftRuns, rightRuns);
        if (leftRuns.HasSimpleFields || rightRuns.HasSimpleFields)
        {
            var changedOps = shaped.Where(op => op.Kind != IrTokenOpKind.Equal).ToList();
            ExpandSimpleFieldsUnderEdits(
                (leftRuns, changedOps.Select(op => LeftSpanPositions(leftTokens, op))),
                (rightRuns, changedOps.Select(op => RightSpanPositions(rightTokens, op))));
        }
        static bool Shares(IrTokenOp op) => op.Kind is IrTokenOpKind.Equal or IrTokenOpKind.FormatChanged;
        // Move ranges are paragraph-level: Word loses an edit beside a range inside a hyperlink, and a link split at
        // the ranges would not accept or reject to one link. So shared text is cut at hyperlink edges, and the text
        // of a hyperlink that holds an edit, on either side, is part of the edit.
        XElement? LinkAt(int token) =>
            leftRuns.HyperlinksIn(leftTokens[token].StartChar, leftTokens[token].EndChar).FirstOrDefault();
        IEnumerable<IrTokenOp> CutAtLinks(IrTokenOp op)
        {
            for (int start = op.LeftStart, end; start < op.LeftEnd; start = end)
            {
                var link = LinkAt(start);
                for (end = start + 1; end < op.LeftEnd && LinkAt(end) == link; end++) { }
                int shift = op.RightStart - op.LeftStart;
                yield return op with { LeftStart = start, LeftEnd = end, RightStart = start + shift, RightEnd = end + shift };
            }
        }
        var ops = shaped.SelectMany(op => Shares(op) ? CutAtLinks(op) : new[] { op }).ToList();
        var spans = ops.Select(op => (Left: LeftSpanPositions(leftTokens, op), Right: RightSpanPositions(rightTokens, op)))
            .ToList();
        IEnumerable<XElement> Links(int i) => leftRuns.HyperlinksIn(spans[i].Left.Start, spans[i].Left.End)
            .Concat(rightRuns.HyperlinksIn(spans[i].Right.Start, spans[i].Right.End));
        var edited = Enumerable.Range(0, ops.Count).Where(i => !Shares(ops[i])).SelectMany(Links).ToHashSet();
        var shared = Enumerable.Range(0, ops.Count).Select(i => Shares(ops[i]) && !Links(i).Any(edited.Contains)).ToArray();

        var moved = isFrom ? RevKind.MoveFrom : RevKind.MoveTo;
        var content = new List<XElement>();
        XElement? rangeEnd = null;
        for (int i = 0; i < ops.Count; i++)
        {
            var op = ops[i];
            var ((ls, le), (rs, re)) = spans[i];
            if (!shared[i])
            {
                if (rangeEnd is not null)
                    content.Add(rangeEnd);
                rangeEnd = null;
                if (isFrom && op.LeftEnd > op.LeftStart)
                    content.AddRange(leftRuns.Slice(ls, le).SelectMany(r => WrapFieldAware(r, RevKind.Del, state, wholeParagraph: true)));
                else if (!isFrom && op.RightEnd > op.RightStart)
                    content.AddRange(rightRuns.Slice(rs, re).SelectMany(r => WrapFieldAware(r, RevKind.Ins, state, wholeParagraph: true)));
                continue;
            }
            if (rangeEnd is null)
            {
                (var rangeStart, rangeEnd) = CreateMoveRange(isFrom, state.MoveName(gid), state);
                content.Add(rangeStart);
            }
            var runs = isFrom ? leftRuns.Slice(ls, le)
                : op.Kind == IrTokenOpKind.FormatChanged ? FormatChangedRuns(leftRuns, ls, le, rs, re, rightRuns.Slice, state)
                : rightRuns.Slice(rs, re);
            content.AddRange(runs.SelectMany(r => WrapFieldAware(r, moved, state, wholeParagraph: true)));
        }
        if (rangeEnd is not null)
            content.Add(rangeEnd);
        return CoalesceAdjacentHyperlinks(content);
    }

    /// <summary>Wrap every run-level child of a paragraph in the given move/revision kind (like
    /// <see cref="MarkWholeParagraph"/> but kind-parameterized) and mark the paragraph mark accordingly.</summary>
    private static void MarkWholeParagraphAs(XElement para, RevKind kind, RenderState state)
    {
        var pPr = para.Element(W.pPr);
        var runChildren = para.Elements().Where(e => e.Name != W.pPr).ToList();
        foreach (var child in runChildren)
            child.Remove();
        var wrapped = runChildren.SelectMany(c => WrapFieldAware(c, kind, state, wholeParagraph: true)).ToList();
        if (pPr != null)
            pPr.AddAfterSelf(wrapped);
        else
            para.AddFirst(wrapped);
        MarkParagraphMark(para, kind, state);
    }

    /// <summary>Bracket a paragraph's run-level content with a move range: insert a
    /// <c>w:moveFromRangeStart</c>/<c>w:moveToRangeStart</c> (id + name + author + date) as the first run-level
    /// child (after pPr) and the matching <c>…RangeEnd</c> (same id) as the last child.</summary>
    private static void BracketParagraphWithMoveRange(XElement para, bool isFrom, string moveName, RenderState state)
    {
        var (start, end) = CreateMoveRange(isFrom, moveName, state);
        var pPr = para.Element(W.pPr);
        if (pPr != null)
            pPr.AddAfterSelf(start);
        else
            para.AddFirst(start);
        para.Add(end);
    }

    /// <summary>A move range's start (id + name + author + date) and its matching end (same id).</summary>
    private static (XElement Start, XElement End) CreateMoveRange(bool isFrom, string moveName, RenderState state)
    {
        int rangeId = state.NextId();
        var start = new XElement(isFrom ? W.moveFromRangeStart : W.moveToRangeStart,
            new XAttribute(W.id, rangeId),
            new XAttribute(W.name, moveName),
            new XAttribute(W.author, state.AuthorOverride ?? state.Settings.AuthorForRevisions),
            new XAttribute(W.date, state.Settings.DateTimeForRevisions));
        var end = new XElement(isFrom ? W.moveFromRangeEnd : W.moveToRangeEnd, new XAttribute(W.id, rangeId));
        return (start, end);
    }

    /// <summary>
    /// Emit one half of a relocated TABLE as native move markup, the shape Word's own compare writes for a
    /// table that moved (issue #844): every row marked deleted (source) or inserted (destination) in its
    /// <c>w:trPr</c>, every cell paragraph's content wrapped in <c>w:moveFrom</c>/<c>w:moveTo</c>, and the rows
    /// bracketed by a move range sharing the group's <c>w:name</c> (CT_Tbl admits range markup among its
    /// rows). Accept removes the source rows and keeps the destination; reject does the reverse — the empty
    /// table left behind is dropped by the accept/reject passes, as for a whole-table insert or delete. The
    /// complete left and right tables are emitted even for a moved-and-edited table, for the same reason a
    /// moved-and-edited paragraph is: nested ordinary revisions inside a move are not interoperable.
    /// </summary>
    private static void EmitTableMove(XElement src, bool isFrom, string moveName, RenderState state, List<XElement> sink)
    {
        var tbl = StripUnids(new XElement(src));
        if (!isFrom)
        {
            state.RegisterMediaReferences(tbl);
            foreach (var paragraph in tbl.Descendants(W.p))
                BindChangedDefaultParagraphStyle(paragraph, state);
        }
        MarkWholeTable(tbl, isFrom ? RevKind.MoveFrom : RevKind.MoveTo, state);

        var (start, end) = CreateMoveRange(isFrom, moveName, state);
        if ((tbl.Element(W.tblGrid) ?? tbl.Element(W.tblPr)) is { } shell)
            shell.AddAfterSelf(start);
        else
            tbl.AddFirst(start);
        tbl.Add(end);
        sink.Add(tbl);
    }

    // ----------------------------------------------------------------- paragraph emission

    /// <summary>
    /// Emit a block (paragraph or table) verbatim — no revision markup — cloned from its source element.
    /// Right-side runs may reference right-only media; their relationship ids are remapped on import.
    /// <paramref name="equalLeftAnchor"/> names the LEFT block of a content-equal pair, whose original
    /// decides whether a dirty-left render may still keep the right original's markup.
    /// </summary>
    private static void EmitVerbatim(
        string? anchor, IrDocument doc, RenderState state, List<XElement> sink, bool fromRight,
        string? equalLeftAnchor = null)
    {
        var src = SourceElement(anchor, doc);
        if (src == null)
            return;
        // Word-parity preservation: an EQUAL block emits the ORIGINAL right element(s) — pre-existing
        // input revision markup intact — when PreserveInputRevisions mapped a group; otherwise the
        // accepted working element exactly as before. A multi-member group carries the mark-deleted
        // paragraphs the document-level accept merged away; they vanish again on accept, so the accept
        // round-trip is unchanged. (The map only ever holds right-body elements, so left-side and
        // composite lookups are no-ops.) With a dirty LEFT, only a pending change both inputs share is kept.
        var group = state.PreservedGroup(src) ??
            (SourceElement(equalLeftAnchor, state.Left) is { } equalLeft ? state.SharedPreservedGroup(equalLeft, src) : null);
        if (group != null)
        {
            foreach (var member in group)
            {
                if (IsCarriedRemovedTable(member))
                {
                    EmitCarriedRemovedTable(member, state, sink);
                    continue;
                }
                var preserved = NormalizePreservedClone(new XElement(member), state);
                if (fromRight)
                    state.RegisterMediaReferences(preserved);
                sink.Add(StripUnids(preserved));
            }
            return;
        }
        var clone = new XElement(src);
        if (fromRight)
        {
            state.RegisterMediaReferences(clone);
            if (state.ChangedDefaultParagraphStyleId is not null)
            {
                var leftParagraphs = SourceElement(equalLeftAnchor, state.Left)?.DescendantsAndSelf(W.p).ToArray();
                var rightParagraphs = src.DescendantsAndSelf(W.p).ToArray();
                var clones = clone.DescendantsAndSelf(W.p).ToArray();
                for (int i = 0; i < clones.Length; i++)
                {
                    BindChangedDefaultParagraphStyle(clones[i], state);
                    if (leftParagraphs?.Length == clones.Length)
                        ApplyBlockFormatChanges(clones[i], leftParagraphs[i], rightParagraphs[i], state);
                }
            }
        }
        sink.Add(StripUnids(clone));
    }

    /// <summary>
    /// Emit a whole block with EVERY run wrapped as a single revision kind (insert or delete), and the
    /// paragraph mark marked correspondingly. For a TABLE, the conservative fallback wraps every leaf run in
    /// the table and marks every paragraph mark — accept/reject still resolve the whole table correctly.
    /// </summary>
    private static void EmitWholeBlock(
        string? anchor,
        IrDocument doc,
        RenderState state,
        List<XElement> sink,
        RevKind kind,
        bool fromRight,
        bool projectLeftDeletionAsInsertion = false,
        XElement? acceptedCopy = null)
    {
        var src = SourceElement(anchor, doc);
        if (src == null)
            return;
        // Word-parity preservation: an INSERTED right-only block is built from the ORIGINAL right
        // element(s) when PreserveInputRevisions mapped a group, so the input's own w:ins/w:del markup
        // rides through — MarkWholeParagraph leaves foreign wrappers as-is (never nesting a same-kind
        // wrapper) and wraps only the plain runs as this diff's insertion; MarkParagraphMark keeps a
        // foreign mark marker (a multi-member group's mark-deleted members vanish again on accept, so
        // the accept round-trip is unchanged).
        var group = fromRight
            ? state.PreservedGroup(src)
            : IsDeleteGrade(kind) ? state.ProjectableLeftDeletionGroup(src) : null;
        bool projectsLeftDeletionAsInsertion = false;
        if (group == null && fromRight && projectLeftDeletionAsInsertion && kind == RevKind.Ins &&
            state.ProjectableLeftInsertionOriginal(src) is { } leftDeletion)
        {
            group = new List<XElement> { leftDeletion };
            projectsLeftDeletionAsInsertion = true;
        }
        if (group != null)
        {
            foreach (var member in group)
            {
                if (fromRight && !projectsLeftDeletionAsInsertion && IsCarriedRemovedTable(member))
                {
                    // Already deleted in the input: emitted as it stands, never re-marked as this diff's
                    // insertion (issue #866).
                    EmitCarriedRemovedTable(member, state, sink);
                    continue;
                }
                var preserved = NormalizePreservedClone(new XElement(member), state, redrawn: true);
                if (!fromRight)
                    ProjectLeftInsertionsAsDeletions(preserved);
                else if (projectsLeftDeletionAsInsertion)
                    ProjectLeftDeletionsAsInsertions(preserved);

                // The reverse projection clones a raw LEFT source. Its media relationships already belong to
                // the output package (which is a clone of LEFT), so it must not enter the RIGHT import path.
                EmitOneWholeBlock(preserved, state, sink, kind,
                    fromRight: fromRight && !projectsLeftDeletionAsInsertion);
            }
            return;
        }
        var clone = acceptedCopy ?? new XElement(src);
        if (IsDeleteGrade(kind) &&
            ResolveBlock(anchor, doc) is IrParagraph deletedParagraph &&
            deletedParagraph.List is not null &&
            !string.IsNullOrEmpty(deletedParagraph.ResolvedListMarker))
        {
            StampOriginalNumberingMarker(
                clone, deletedParagraph.List, deletedParagraph.ResolvedListMarker, state);
        }
        EmitOneWholeBlock(clone, state, sink, kind, fromRight);
    }

    /// <summary>The single-block tail of <see cref="EmitWholeBlock"/>: strip engine bookkeeping, register
    /// media, revision-mark per block kind, and emit.</summary>
    private static void EmitOneWholeBlock(XElement clone, RenderState state, List<XElement> sink, RevKind kind, bool fromRight)
    {
        StripUnids(clone);
        if (fromRight)
        {
            state.RegisterMediaReferences(clone);
            foreach (var paragraph in clone.DescendantsAndSelf(W.p))
                BindChangedDefaultParagraphStyle(paragraph, state);
        }

        if (clone.Name == W.p)
        {
            MarkWholeParagraph(clone, kind, state);
            sink.Add(clone);
        }
        else if (clone.Name == W.tbl)
        {
            MarkWholeTable(clone, kind, state);
            sink.Add(clone);
        }
        else
        {
            // Opaque/section-break block: no run model. Emit verbatim — a structural change that carries no
            // text contributes nothing to the text-level invariant, and wrapping it is neither needed nor
            // schema-safe. (Reject/accept leave it in place either way; the invariant ignores it.)
            sink.Add(clone);
        }
    }

    /// <summary>
    /// Emit one whole block-level content control.  OOXML does not permit a bare <c>w:ins</c>/<c>w:del</c>
    /// around the control envelope: its property/binding shell would then survive the opposite revision view.
    /// Word represents an inserted/deleted control with two paired custom-XML range boundaries: one crosses the
    /// opening <c>w:sdt</c> tag and one crosses its closing tag.  The range layer toggles the wrapper; the
    /// recursively marked payload toggles the content after a delete-range accept collapses that wrapper.
    /// </summary>
    private static void EmitWholeSdt(
        string? anchor, IrDocument doc, RenderState state, List<XElement> sink, RevKind kind, bool fromRight)
    {
        var src = SourceElement(anchor, doc);
        if (src == null || BlockWrapperContent(src) is null)
            return;

        var sdt = StripUnids(new XElement(src));
        if (fromRight)
        {
            state.RegisterMediaReferences(sdt);
            foreach (var paragraph in sdt.Descendants(W.p))
                BindChangedDefaultParagraphStyle(paragraph, state);
        }

        var boundaries = MarkWholeSdtEnvelope(sdt, kind, state);
        sink.Add(boundaries.Before);
        sink.Add(sdt);
        sink.Add(boundaries.After);
    }

    /// <summary>
    /// Mark a control envelope and all of its block payload.  For a nested control the returned boundaries are
    /// inserted as siblings in its parent's <c>w:sdtContent</c>; for the outer control they are emitted by
    /// <see cref="EmitWholeSdt"/> around the cloned <c>w:sdt</c>.  The two range IDs are intentionally
    /// distinct: the first captures the SDT's start tag and the second its end tag, which is the pairing shape
    /// <see cref="RevisionProcessor"/> recognizes when accepting a deleted control.
    /// </summary>
    private static (XElement Before, XElement After) MarkWholeSdtEnvelope(XElement sdt, RevKind kind, RenderState state)
    {
        var content = BlockWrapperContent(sdt)!;
        foreach (var child in content.Elements().Where(e => e.Name != W.customXmlPr).ToList())
            MarkWholeSdtContentChild(child, kind, state);

        var startName = IsDeleteGrade(kind) ? W.customXmlDelRangeStart : W.customXmlInsRangeStart;
        var endName = IsDeleteGrade(kind) ? W.customXmlDelRangeEnd : W.customXmlInsRangeEnd;

        return Internal.StructuredRevisionOps.AddCrossBoundaryMarkers(
            content,
            startName,
            endName,
            name => new XElement(name, state.RevisionAttributes()));
    }

    /// <summary>Whether a story, cell or note child is block content the ops render (a paragraph, table, or
    /// block wrapper), as opposed to the container's own properties.</summary>
    internal static bool IsBlockContent(XElement e) =>
        e.Name == W.p || e.Name == W.tbl || e.Name == W.sdt || e.Name == W.customXml;

    /// <summary>
    /// The element holding a block wrapper's content: <c>w:sdtContent</c> for a content control, the
    /// <c>w:customXml</c> element itself (its <c>w:customXmlPr</c> first) for a custom-XML wrapper, or null
    /// when <paramref name="wrapper"/> is neither a well-formed control nor a custom-XML element.
    /// </summary>
    private static XElement? BlockWrapperContent(XElement wrapper) =>
        wrapper.Name == W.sdt ? wrapper.Element(W.sdtContent)
        : wrapper.Name == W.customXml ? wrapper
        : null;

    /// <summary>
    /// Mark payload carried by a block wrapper without losing legal intermediate containers.  Paragraphs and
    /// tables own the established whole-block revision shapes; nested <c>w:sdt</c>/<c>w:customXml</c> wrappers
    /// receive their own envelope ranges. Inline SDT payloads can be direct runs, so they are wrapped at run
    /// granularity too. Any other container is descended so it does not leave visible paragraphs unmarked after
    /// an enclosing delete-range acceptance.
    /// </summary>
    private static void MarkWholeSdtContentChild(XElement child, RevKind kind, RenderState state)
    {
        if (IsComposedAnnotationRevision(child, state)) return;
        if (child.Name == W.p)
        {
            MarkWholeParagraph(child, kind, state);
            return;
        }
        if (child.Name == W.tbl)
        {
            MarkWholeTable(child, kind, state);
            return;
        }
        if (BlockWrapperContent(child) is not null)
        {
            var boundaries = MarkWholeSdtEnvelope(child, kind, state);
            child.AddBeforeSelf(boundaries.Before);
            child.AddAfterSelf(boundaries.After);
            return;
        }

        // A bookmark or comment range between the wrapper's blocks belongs to this copy's view only, like its
        // runs: a deleted wrapper accepts by collapsing to its content, so an unmarked marker would outlive it
        // next to the inserted copy's (issue #1149).
        if (IsBlockLevelMarker(child))
        {
            var revision = new XElement(RevElementName(IsDeleteGrade(kind) ? RevKind.Del : RevKind.Ins),
                state.RevisionAttributes());
            child.ReplaceWith(revision);
            revision.Add(child);
            return;
        }

        if (child.Name == W.r || child.Name == W.hyperlink || child.Name == W.smartTag || child.Name == W.fldSimple ||
            IsEquation(child) || IsDeletionInsideInsertion(child, kind, state))
        {
            var replacement = WrapFieldAware(child, kind, state).Cast<object>().ToArray();
            child.ReplaceWith(replacement);
            return;
        }

        // Any other container keeps its shell verbatim; descend into its block-bearing children. Raw leaf
        // metadata has no visible payload.
        foreach (var nested in child.Elements().ToList())
            MarkWholeSdtContentChild(nested, kind, state);
    }

    /// <summary>
    /// Conservative whole-table revision marking (Task-3 fallback; Task 4 emits row/cell-precise markup). Mark
    /// EVERY row inserted/deleted (<c>w:trPr/w:ins</c> or <c>w:trPr/w:del</c>) AND every contained run +
    /// paragraph mark, so accept/reject toggle the whole table cleanly: accept of an all-rows-deleted table
    /// removes every row (RevisionProcessor's <c>w:tr/w:trPr/w:del</c> → remove-row rule) and the empty table
    /// is dropped; reject of an all-rows-inserted table does the same after the ins→del reversal. With a move
    /// kind the rows are still marked deleted (<see cref="RevKind.MoveFrom"/>) or inserted
    /// (<see cref="RevKind.MoveTo"/>) while the paragraphs carry the move (see <see cref="EmitTableMove"/>).
    /// </summary>
    private static void MarkWholeTable(XElement tbl, RevKind kind, RenderState state)
    {
        // Rows inside structured wrappers belong to the table too: accept treats the table as
        // removed only when EVERY owned row is deleted, so an unmarked wrapped row would survive.
        foreach (var tr in WordprocessingMLUtil.TableRows(tbl).ToList())
        {
            // Mark the row inserted/deleted via w:trPr/w:ins|w:del.
            var trPr = tr.Element(W.trPr);
            if (trPr == null)
            {
                trPr = new XElement(W.trPr);
                tr.AddFirst(trPr);   // trPr is the first child of tr per schema order
            }
            // PreserveInputRevisions: a preserved ORIGINAL row that already carries a foreign row marker
            // (Arthur's inserted/deleted row) keeps it — same rule as MarkParagraphMark. Unreachable when
            // the flag is off (accept-view sources carry none).
            bool foreignRowMark = state.Settings.PreserveInputRevisions &&
                trPr.Elements().Any(e => e.Name == W.ins || e.Name == W.del);
            if (!foreignRowMark)
            {
                // In w:trPr the row-revision markers w:ins/w:del come at the END of the property order (after
                // cnfStyle/trHeight/cantSplit/…, before only w:trPrChange) — so APPEND, never AddFirst, or a
                // following w:trHeight becomes schema-invalid.
                trPr.Elements().Where(e => e.Name == W.ins || e.Name == W.del).Remove();
                // A moved table's rows are deleted at the source and inserted at the destination; only their
                // content carries the move (EmitTableMove).
                bool rowInserted = kind is RevKind.Ins or RevKind.MoveTo;
                trPr.Add(new XElement(rowInserted ? W.ins : W.del, state.RevisionAttributes()));
            }

            // Mark every paragraph in the row's cells (runs + paragraph mark).
            foreach (var p in tr.Descendants(W.p).ToList())
            {
                if (kind is RevKind.MoveFrom or RevKind.MoveTo)
                    MarkWholeParagraphAs(p, kind, state);
                else
                    MarkWholeParagraph(p, kind, state);
            }
        }
    }

    /// <summary>
    /// Wrap every run-level child of a paragraph in <c>w:ins</c>/<c>w:del</c> (converting <c>w:t</c>→
    /// <c>w:delText</c> for deletions) and mark the paragraph mark inserted/deleted in <c>w:pPr/w:rPr</c>.
    /// </summary>
    private static void MarkWholeParagraph(XElement para, RevKind kind, RenderState state)
    {
        var pPr = para.Element(W.pPr);
        var runChildren = para.Elements().Where(e => e.Name != W.pPr).ToList();
        foreach (var child in runChildren)
            child.Remove();

        var wrapped = new List<XElement>();
        foreach (var child in runChildren)
        {
            // A content-control wrapper has native custom-XML range revisions that make the envelope itself
            // reversible. Ordinary w:del/w:ins can only toggle its runs, leaving an empty w:sdt behind in the
            // opposite view. Mark the full envelope here, then retain its range boundaries as paragraph-level
            // siblings while the payload receives run revisions inside MarkWholeSdtEnvelope.
            if (child.Name == W.sdt && child.Element(W.sdtContent) is not null)
            {
                var boundaries = MarkWholeSdtEnvelope(child, kind, state);
                wrapped.Add(boundaries.Before);
                wrapped.Add(child);
                wrapped.Add(boundaries.After);
                continue;
            }
            // A reviewer's deletion inside an inserted paragraph must go away with that
            // paragraph on Reject All. Keep its author inside the comparison's insertion.
            if (IsComposedAnnotationRevision(child, state) ||
                state.Settings.PreserveInputRevisions && PreservedWrapperNames.Contains(child.Name) &&
                !IsDeletionInsideInsertion(child, kind, state))
                wrapped.Add(child);
            else
                wrapped.AddRange(WrapFieldAware(child, kind, state));
        }

        // Re-insert wrapped runs after pPr (or at the front if no pPr).
        if (pPr != null)
            pPr.AddAfterSelf(wrapped);
        else
            para.AddFirst(wrapped);

        MarkParagraphMark(para, kind, state);
    }

    /// <summary>
    /// Wrap a single run-level element (<c>w:r</c>, <c>w:hyperlink</c>, …) in a revision element. For a
    /// deletion, <c>w:t</c> descendants become <c>w:delText</c> so the markup round-trips through
    /// <see cref="RevisionProcessor"/> (accept drops the whole <c>w:del</c>; reject swaps it to <c>w:ins</c>
    /// and <c>delText</c>→<c>t</c>).
    /// </summary>
    private static XElement WrapRunLevel(XElement runLevel, RevKind kind, RenderState state)
    {
        // A w:hyperlink (and sdt/smartTag) is NOT a valid child of w:ins/w:del — the schema requires the
        // hyperlink OUTSIDE: w:hyperlink > w:ins > w:r. So for a container, keep the wrapper and wrap its inner
        // run-level children individually. For a plain run-level element (w:r, bookmark, …) wrap it directly.
        // (A w:fldSimple is handled upstream by ExpandFieldForRevision — it is EXPANDED to fldChar runs before
        // reaching here, since w:fldSimple is not in w:del's content model and keeping its wrapper bare would
        // leave a dangling empty field on accept/reject.)
        bool insGrade = !IsDeleteGrade(kind);
        if (runLevel.Name == W.hyperlink || runLevel.Name == W.sdt || runLevel.Name == W.smartTag)
        {
            var container = new XElement(runLevel.Name, runLevel.Attributes());
            if (insGrade)
                state.RegisterMediaReferences(container);   // hyperlink r:id rides on the container element
            // Wrap every run-level CHILD (descending through a w:sdtContent wrapper); structural children
            // (e.g. sdtPr) pass through untouched.
            foreach (var child in runLevel.Elements())
                container.Add(WrapContainerChild(child, kind, state));
            return container;
        }

        var clone = new XElement(runLevel);
        // A move source retains ordinary text and field instructions; only a deletion uses delText.
        if (kind == RevKind.Del)
            RevisionOps.SpellTextAsDeleted(clone);
        var rev = new XElement(RevElementName(kind), state.RevisionAttributes(), clone);
        if (insGrade)
            state.RegisterMediaReferences(clone);   // the cloned run is the live tree node media import remaps
        return rev;
    }

    private static bool IsDeletionInsideInsertion(XElement child, RevKind kind, RenderState state) =>
        kind == RevKind.Ins && child.Name == W.del && state.Settings.PreserveInputRevisions;

    /// <summary>
    /// Wrap a child of a run-level container (see <see cref="WrapRunLevel"/>). A run-level child
    /// (<c>w:r</c>/<c>w:hyperlink</c>/<c>w:smartTag</c>/<c>w:sdt</c>) is wrapped in the revision element; a
    /// <c>w:sdtContent</c> is PRESERVED as a wrapper and its OWN run-level children wrapped. The runs of an
    /// inline content control live under <c>w:sdtContent</c>, NOT as direct <c>w:sdt</c> children, and
    /// <c>w:ins</c>/<c>w:del</c> is a valid child of <c>w:sdtContent</c>. Without this descent an
    /// inserted/deleted <c>w:sdt</c>'s content was emitted BARE (no <c>w:ins</c>/<c>w:del</c>), so
    /// <see cref="RevisionProcessor"/> reject did not strip it — the content leaked through, breaking the
    /// <c>reject ≡ left</c> contract. A bookmark's start or end is wrapped too, as it is directly in the paragraph: left
    /// untracked in a link, it stayed in the view that drops the paragraph, empty (issue #1957). Structural children
    /// (<c>w:sdtPr</c>, …) pass through untouched.
    /// </summary>
    private static IEnumerable<XElement> WrapContainerChild(XElement child, RevKind kind, RenderState state)
    {
        // Fields need expansion and custom XML and content controls need envelope marks, also inside another container.
        if (child.Name == W.fldSimple || NeedsEnvelopeMarks(child) || IsDeletionInsideInsertion(child, kind, state))
            return WrapFieldAware(child, kind, state);
        if (child.Name == W.r || child.Name == W.hyperlink || child.Name == W.smartTag || child.Name == W.sdt ||
            child.Name == W.bookmarkStart || child.Name == W.bookmarkEnd || IsEquation(child))
            return new[] { WrapRunLevel(child, kind, state) };
        if (child.Name == W.sdtContent)
        {
            var content = new XElement(child.Name, child.Attributes());
            foreach (var inner in child.Elements())
                content.Add(WrapContainerChild(inner, kind, state));
            return new[] { content };
        }
        return new[] { new XElement(child) };
    }

    /// <summary>Mark a paragraph's end-of-paragraph mark inserted/deleted: an EMPTY <c>w:ins</c>/<c>w:del</c>
    /// inside <c>w:pPr/w:rPr</c> (the encoding <see cref="RevisionProcessor"/> recognizes — accept of a
    /// deleted mark merges the paragraph with the following one; reject restores it). The paragraph mark
    /// supports only <c>w:ins</c>/<c>w:del</c>, so a move FROM marks the mark deleted (del-grade) and a move
    /// TO marks it inserted (ins-grade).</summary>
    private static void MarkParagraphMark(XElement para, RevKind kind, RenderState state)
    {
        // PreserveInputRevisions: a preserved ORIGINAL paragraph whose mark already carries a revision
        // marker (a foreign mark-insertion or mark-deletion) keeps it — the input's own paragraph-structure
        // revision is the Word-parity fact, and stamping ours would re-attribute (or resurrect) it. A
        // foreign mark-DELETED paragraph still vanishes on accept, so the accept round-trip is unchanged.
        // Unreachable when the flag is off: accept-view sources carry no mark markers.
        if (state.Settings.PreserveInputRevisions &&
            para.Element(W.pPr)?.Element(W.rPr) is { } presentRPr &&
            presentRPr.Elements().Any(e =>
                e.Name == W.ins || e.Name == W.del || e.Name == W.moveFrom || e.Name == W.moveTo))
            return;

        var pPr = para.Element(W.pPr);
        if (pPr == null)
        {
            pPr = new XElement(W.pPr);
            para.AddFirst(pPr);
        }
        var rPr = pPr.Element(W.rPr);
        if (rPr == null)
        {
            rPr = new XElement(W.rPr);
            // The paragraph-mark w:rPr is near the END of pPr's schema order — after the paragraph-level
            // properties (pStyle, numPr, spacing, …) and before only w:sectPr / w:pPrChange. Insert it there,
            // NOT at the front (AddFirst would put it before w:pStyle, which the schema rejects).
            var sectPr = pPr.Element(W.sectPr);
            var pPrChange = pPr.Element(W.pPrChange);
            if (sectPr != null)
                sectPr.AddBeforeSelf(rPr);
            else if (pPrChange != null)
                pPrChange.AddBeforeSelf(rPr);
            else
                pPr.Add(rPr);
        }
        var markName = IsDeleteGrade(kind) ? W.del : W.ins;
        // A projected mark history is unnecessary on a newly inserted pilcrow, which vanishes
        // on reject. Restoring that history first would erase its structural insertion marker.
        if (markName == W.ins && state.ProjectedPropertyRevisionIds is not null)
            rPr.Elements(W.rPrChange).Remove();
        // Remove any pre-existing ins/del marker (idempotence) then add the new one FIRST inside rPr.
        rPr.Elements().Where(e => e.Name == W.ins || e.Name == W.del).Remove();
        rPr.AddFirst(new XElement(markName, state.RevisionAttributes()));
    }

    /// <summary>
    /// Emit a FormatOnly paragraph: the RIGHT paragraph's text/structure with each run stamped a
    /// <c>w:rPrChange</c> carrying the LEFT run's old <c>w:rPr</c> at the aligned char position. The two
    /// paragraphs are ContentHash-equal (same text), so the left char at offset k matches the right char at
    /// offset k and the left rPr is recoverable positionally. Accept keeps the right formatting; reject
    /// restores the left. A non-paragraph FormatOnly pair (no run model) emits the right block verbatim.
    /// </summary>
    private static void EmitFormatOnlyParagraph(IrEditOp op, RenderState state, List<XElement> sink)
    {
        var rightPara = SourceElement(op.RightAnchor, state.RightSource);
        var leftPara = SourceElement(op.LeftAnchor, state.Left);
        if (rightPara == null || rightPara.Name != W.p || leftPara == null || leftPara.Name != W.p)
        {
            EmitVerbatim(op.RightAnchor, state.RightSource, state, sink, fromRight: true);
            return;
        }

        var leftRuns = new SourceRunModel(leftPara);
        var newPara = new XElement(W.p);
        var rightPPr = rightPara.Element(W.pPr);
        if (rightPPr != null)
        {
            var stamped = StripUnids(new XElement(rightPPr));
            DropUnresolvableStyleRef(stamped, state);
            newPara.Add(stamped);
        }
        ApplyBlockFormatChanges(newPara, leftPara, rightPara, state);
        StampResolvedNumberingChange(newPara, op.LeftAnchor, op.RightAnchor, state);

        // The two paragraphs are content-equal, so each run of the revision finds its original formatting at the
        // same place in the original's run model: text by its offset, a symbol, tab or other run child by the same
        // child at the same offset (issue #1784). A run inside a hyperlink is found the same way.
        var alignment = leftRuns.AlignRunsOf(new SourceRunModel(rightPara));
        foreach (var child in rightPara.Elements().Where(e => e.Name != W.pPr))
        {
            var clone = StripUnids(new XElement(child));
            var splits = new List<(XElement Run, List<XElement> Pieces)>();
            foreach (var (source, copy) in child.DescendantsAndSelf(W.r).Zip(clone.DescendantsAndSelf(W.r)).ToList())
            {
                if (!alignment.TryGetValue(source, out var original) || original.Count == 0)
                    continue;
                // A run whose original formatting is its own (the paragraph changed only its paragraph or section
                // properties, or other runs changed) carries no run-format revision (issue #1775).
                var own = copy.Element(W.rPr);
                if (original.All(piece => SourceRunModel.SameStampedRPr(piece.RPr, own)))
                    continue;
                // A run whose content the original holds in several formats (Word re-split the runs) is split where
                // the original formatting changes, so reject restores each part's own; a run whose content cannot be
                // placed exactly archives the first original formatting that differs from its own.
                if (SplitAtOriginalFormats(source, copy, original, state) is { } pieces)
                    splits.Add((copy, pieces));
                else
                    ApplyRPrChange(copy, original.First(piece => !SourceRunModel.SameStampedRPr(piece.RPr, own)).RPr, state);
            }
            foreach (var (run, pieces) in splits.Where(split => split.Run != clone))
                run.ReplaceWith(pieces);
            // Register what is emitted: a split top-level run is replaced by its pieces, and the media and note
            // reference imports must rewrite the pieces' relationship ids, not the discarded clone's.
            var emitted = splits.FirstOrDefault(split => split.Run == clone).Pieces ?? new List<XElement> { clone };
            foreach (var node in emitted)
                state.RegisterMediaReferences(node);
            newPara.Add(emitted);
        }
        CarryOriginalOnlyBookmarks(newPara, leftPara, state);
        sink.Add(newPara);
    }

    /// <summary>
    /// Carry into a body or note block copied from the revised document the bookmarks the original's copy of it holds under names
    /// the revised document does not use, as deletions, so Reject All restores them (issue #1953). Bookmarks take no room
    /// in the text, so such a block is equal, or differs only in format, and only the revised copy went into the redline:
    /// a bookmark the original had there was lost, such as a heading's <c>_Toc</c> bookmark that Word renamed when it
    /// rebuilt a table of contents, and the original's references to it, in the contents' deleted copy, were left
    /// dangling. A name the revised document uses anywhere stays its own: the redline names a bookmark once. With
    /// <see cref="IrDiffSettings.PreserveInputRevisions"/>, a revised copy that keeps pending changes of its own reads as
    /// the original does once those changes are accepted, so the bookmark is placed by that view's text (issue #1957); an
    /// original that keeps pending changes is not carried from.
    /// </summary>
    private static void CarryOriginalOnlyBookmarks(XElement emitted, XElement? original, RenderState state)
    {
        static bool HasPendingChange(XElement block) =>
            block.Descendants().Any(e => e.Name == W.ins || e.Name == W.del || e.Name == W.moveFrom || e.Name == W.moveTo);
        if (original is null || state.IsComposite ||
            !original.Ancestors().Any(a => a.Name == W.body || a.Name == W.footnote || a.Name == W.endnote) ||
            state.Settings.PreserveInputRevisions && HasPendingChange(original))
            return;
        CarryMissingBookmarks(emitted, new[] { (-1, original, (string?)null) },
            state.RevisedBookmarkNames ??= NoteBookmarkNames(state.RightSource, null),
            RevKind.Del, state, acceptedView: state.Settings.PreserveInputRevisions && HasPendingChange(emitted));
    }

    /// <summary>
    /// Render a text-equal, format-differing TABLE pair (block-format-change family): emit the RIGHT table
    /// verbatim (its content equals the left's — this is a FormatOnly pair) and stamp the native table-shell
    /// property-revision markers (<c>w:tblPrChange</c>/<c>w:tblGridChange</c>/<c>w:trPrChange</c>/<c>w:tcPrChange</c>)
    /// wherever a shell differs. Rows and cells pair positionally — safe because ContentHash-equality guarantees
    /// an identical row/cell structure. Accept ≡ right shells; reject ≡ left shells.
    /// </summary>
    private static void EmitFormatOnlyTable(IrEditOp op, RenderState state, List<XElement> sink)
    {
        var rightTbl = SourceElement(op.RightAnchor, state.RightSource);
        var leftTbl = SourceElement(op.LeftAnchor, state.Left);
        if (rightTbl == null || leftTbl == null || rightTbl.Name != W.tbl || leftTbl.Name != W.tbl)
        {
            EmitVerbatim(op.RightAnchor, state.RightSource, state, sink, fromRight: true);
            return;
        }

        var newTbl = StripUnids(new XElement(rightTbl));
        state.RegisterMediaReferences(newTbl);
        ApplyTableLevelShellChanges(newTbl, leftTbl, state);

        // FormatOnly ⇒ ContentHash-equal ⇒ identical row/cell structure, so rows pair positionally, as the reader
        // lists them: rows a content control delivers included (issue #1804).
        var leftRows = TableRows(leftTbl);
        var newRows = TableRows(newTbl);
        for (int i = 0; i < newRows.Count && i < leftRows.Count; i++)
            ApplyRowAndCellShellChanges(newRows[i], leftRows[i], state);

        sink.Add(newTbl);
    }

    // ------------------------------------------------------- composite (multi-author) modify path

    /// <summary>
    /// Render ONE base paragraph edited by 2+ reviewers into a single <c>w:p</c> whose run-level content
    /// composes per-span authorship: consecutive <see cref="IrAuthoredTokenOp"/>s sharing
    /// <c>(Author, SourceReviewer)</c> are grouped, and each group is emitted via the shared
    /// <see cref="BuildTokenOpContent"/> with the contributing reviewer's right paragraph as the right source
    /// (so Insert spans, whose RightStart/RightEnd index THAT reviewer's right-token list, resolve correctly)
    /// and <see cref="RenderState.AuthorOverride"/> set to that reviewer. Base-sourced groups
    /// (<c>SourceReviewer == -1</c>, Equal spans) read the BASE paragraph for both sides with no author
    /// override. The cloned <c>pPr</c> is the BASE paragraph's (the paragraph exists on every side and the
    /// composed edits are text-only, so the base pPr is the deterministic accepted-state shape).
    /// <para><paramref name="op"/> carries the MERGED token diff in <c>op.Op.TokenDiff</c> (the apply/json
    /// truth, used by the single-reviewer path) and the per-span authorship in <c>op.AuthoredTokens</c>;
    /// <c>op.SourceRightAnchors</c> maps each contributing reviewer to its right paragraph anchor. The
    /// invariant is the multi-author generalization of the two-way contract: reject-all restores the base
    /// paragraph text; accept-all yields every reviewer's accepted word edits.</para>
    /// </summary>
    internal static void RenderComposedParagraph(
        IrCompositeOp op,
        IrDocument baseIr,
        IReadOnlyList<IrDocument> reviewerIrs,
        RenderState state,
        List<XElement> sink)
    {
        var authored = op.AuthoredTokens?.ToList()
            ?? throw new DocxodusException("RenderComposedParagraph requires op.AuthoredTokens.");
        string? baseAnchor = op.Op.LeftAnchor;
        var basePara = SourceElement(baseAnchor, baseIr);
        if (basePara == null)
        {
            // Defensive: a composed op should always resolve its base paragraph. Fall back to the merged
            // diff via the single-reviewer path so the op is not silently dropped.
            if (op.Op.TokenDiff != null)
                RenderModifiedParagraph(op.Op, op.Op.TokenDiff, state, sink);
            // else: base paragraph AND token diff both missing — nothing to emit; skip.
            return;
        }

        // Base left tokens + run model, built once (every group's Equal/Delete spans read these).
        var leftTokens = ParagraphRenderTokens(baseAnchor, baseIr, state.Settings);
        var leftRuns = new SourceRunModel(basePara);

        // Per-reviewer right paragraph: tokens + run model, resolved from op.SourceRightAnchors (each
        // contributing reviewer's OWN right paragraph for this base block) and cached so a reviewer with
        // several disjoint word edits builds its model once.
        var fieldSources = new Dictionary<int, SourceBoundarySource> { [-1] = new(leftTokens, leftRuns) };
        foreach (var source in op.SourceRightAnchors ?? IrNodeList.Empty<IrSourceRightAnchor>())
        {
            var tokens = ParagraphRenderTokens(source.Anchor, reviewerIrs[source.Reviewer], state.Settings);
            var paragraph = SourceElement(source.Anchor, reviewerIrs[source.Reviewer]);
            var runs = new SourceRunModel(paragraph ?? new XElement(W.p));
            fieldSources[source.Reviewer] = new(tokens, runs, source.Author);
        }
        if (fieldSources.Values.Any(source => source.Runs.HasSimpleFields))
        {
            var changedOps = authored.Where(item => item.Op.Kind != IrTokenOpKind.Equal).ToList();
            ExpandSimpleFieldsUnderEdits(fieldSources.Select(source => (source.Value.Runs, source.Key < 0
                ? changedOps.Select(item => LeftSpanPositions(leftTokens, item.Op))
                : changedOps.Where(item => item.SourceReviewer == source.Key)
                    .Select(item => RightSpanPositions(source.Value.Tokens, item.Op)))).ToArray());
        }
        authored = SyncSourceBoundaries(authored, item => item.Op, (item, tokenOp) => item with { Op = tokenOp },
            item => item.SourceReviewer, leftTokens, leftRuns, fieldSources, out var fieldCharactersBefore);

        var markers = PlanComposedMarkers(op, authored, leftTokens, fieldSources, baseIr, reviewerIrs, state, ref fieldCharactersBefore);

        // Clone the BASE pPr (deterministic; composed edits are text-only).
        var newPara = new XElement(W.p);
        var basePPr = basePara.Element(W.pPr);
        if (basePPr != null)
            newPara.Add(StripUnids(new XElement(basePPr)));

        // Save/restore the shared state's per-op fields so the renderer's outer loop is unaffected.
        var savedAuthor = state.AuthorOverride;
        var savedRightSource = state.RightSource;
        var savedRightSourceId = state.RightSourceId;

        int i = 0;
        var count = authored.Count;
        while (i < count)
        {
            newPara.Add(EmitSourceBoundaries(fieldCharactersBefore?[i], leftRuns, leftRuns, state, reviewerIrs, baseIr));
            // Coalesce ops with the same author/source, stopping at a planned field boundary.
            int reviewer = authored[i].SourceReviewer;
            string author = authored[i].Author;
            int groupStart = i;
            while (i < count && (i == groupStart || fieldCharactersBefore?[i] is null) &&
                   authored[i].SourceReviewer == reviewer &&
                   string.Equals(authored[i].Author, author, StringComparison.Ordinal))
                i++;

            var groupOps = new IrTokenOp[i - groupStart];
            for (int k = 0; k < groupOps.Length; k++)
                groupOps[k] = authored[groupStart + k].Op;
            var subDiff = new IrTokenDiff(IrNodeList.From(groupOps));

            if (reviewer < 0)
            {
                // Base-sourced group (Equal spans): both sides read the base paragraph; no author override.
                state.AuthorOverride = null;
                state.RightSource = baseIr;
                state.RightSourceId = -1;
                newPara.Add(BuildTokenOpContent(subDiff, leftTokens, leftTokens, leftRuns, leftRuns, state, composedMarkers: markers));
            }
            else
            {
                // Reviewer-sourced group: point the right side at THAT reviewer's right paragraph so Insert
                // spans (indexing the reviewer's right-token list) resolve to its runs; Delete spans still
                // read the base (left) model. Author override attributes every emitted revision.
                state.AuthorOverride = author;
                state.RightSource = reviewerIrs[reviewer];
                state.RightSourceId = reviewer;

                var rightTokens = fieldSources[reviewer].Tokens;
                var rightRuns = fieldSources[reviewer].Runs;
                newPara.Add(BuildTokenOpContent(subDiff, leftTokens, rightTokens, leftRuns, rightRuns, state));
            }
        }

        newPara.Add(EmitSourceBoundaries(fieldCharactersBefore?[count], leftRuns, leftRuns, state, reviewerIrs, baseIr));
        state.AuthorOverride = savedAuthor;
        state.RightSource = savedRightSource;
        state.RightSourceId = savedRightSourceId;

        sink.Add(newPara);
    }

    // ----------------------------------------------------------------- fine modify path

    /// <summary>
    /// Render a Modified paragraph from its token diff: build the new paragraph's run-level content by walking
    /// the token-op spans. Equal/FormatChanged spans contribute the RIGHT paragraph's runs over that char
    /// span (unwrapped); Insert spans contribute the RIGHT runs wrapped <c>w:ins</c>; Delete spans contribute
    /// the LEFT runs wrapped <c>w:del</c> (<c>w:t</c>→<c>delText</c>). The paragraph mark: if the two
    /// paragraphs' marks were content-equal we leave it unmarked; Task 3 treats every Modify as a same-mark
    /// edit (paragraph splits/merges are block-level Insert/Delete ops, not Modify), so the mark is never
    /// revision-marked here.
    /// </summary>
    private static void RenderModifiedParagraph(
        IrEditOp op, IrTokenDiff tokenDiff, RenderState state, List<XElement> sink)
    {
        var leftPara = SourceElement(op.LeftAnchor, state.Left);
        var rightPara = SourceElement(op.RightAnchor, state.RightSource);
        if (leftPara == null || rightPara == null)
        {
            // Defensive: fall back to whole-block del+ins if a source element is unexpectedly missing.
            if (op.LeftAnchor != null) EmitWholeBlock(op.LeftAnchor, state.Left, state, sink, RevKind.Del, false);
            if (op.RightAnchor != null) EmitWholeBlock(op.RightAnchor, state.RightSource, state, sink, RevKind.Ins, true);
            return;
        }

        // The new paragraph: clone the RIGHT paragraph's pPr (accepted-state paragraph properties) and rebuild
        // its run-level content from the spans.
        var newPara = new XElement(W.p);
        var rightPPr = rightPara.Element(W.pPr);
        if (rightPPr != null)
        {
            var stamped = StripUnids(new XElement(rightPPr));
            DropUnresolvableStyleRef(stamped, state);
            newPara.Add(stamped);
        }
        ApplyBlockFormatChanges(newPara, leftPara, rightPara, state);
        StampResolvedNumberingChange(newPara, op.LeftAnchor, op.RightAnchor, state);

        if (op.FieldCodeChanges is { } changes && IrPageReference.Changes(leftPara, rightPara) is { } expected &&
            expected.SequenceEqual(changes))
        {
            var entry = new XElement(rightPara);
            if (IrPageReference.Track(leftPara, entry, changes, state.RevisionAttributes))
            {
                newPara.Add(StripUnids(entry).Elements().Where(e => e.Name != W.pPr));
                state.RegisterMediaReferences(newPara);
                sink.Add(newPara);
                return;
            }
        }

        var leftRuns = new SourceRunModel(leftPara);
        var rightRuns = new SourceRunModel(rightPara);

        // Resolve token char spans: a token op's left span is [left[LeftStart].StartChar, left[LeftEnd-1].EndChar)
        // and likewise right. We resolve via the tokenizers so char coordinates match the diff's exactly.
        var leftTokens = ParagraphRenderTokens(op.LeftAnchor, state.Left, state.Settings);
        var rightTokens = ParagraphRenderTokens(op.RightAnchor, state.RightSource, state.Settings);

        newPara.Add(BuildTokenOpContent(tokenDiff, leftTokens, rightTokens, leftRuns, rightRuns, state,
            syncSourceBoundaries: true));
        // Fall back to both whole paragraphs if the script lost an instruction
        // or the tracked version cannot reproduce both source views.
        if (op.FieldCodeChanges is { } fieldCodeChanges
                ? !TrackFieldCodeChanges(newPara, leftPara, rightPara, fieldCodeChanges, state)
                : ResolveBlock(op.LeftAnchor, state.Left) is IrParagraph lp && ResolveBlock(op.RightAnchor, state.RightSource) is IrParagraph rp &&
                  lp.FieldEnvelopeDigest != rp.FieldEnvelopeDigest)
        {
            EmitWholeBlock(op.LeftAnchor!, state.Left, state, sink, RevKind.Del, fromRight: false);
            EmitWholeBlock(op.RightAnchor!, state.RightSource, state, sink, RevKind.Ins, fromRight: true);
            return;
        }
        sink.Add(newPara);
    }

    // Keep the result text once. Track the instruction and, for a new field,
    // its delimiters. Check both views before using the paragraph.
    private static bool TrackFieldCodeChanges(XElement paragraph, XElement left, XElement right, IrNodeList<IrFieldCodeChange> expected,
        RenderState state)
    {
        // Words spelled differently on the two sides (a no-break space for a space) are already drawn deleted and
        // inserted, a field among them included. Tracking that field's code again would nest one revision in another.
        static bool Revised(XElement? run) => run?.Ancestors().Any(a => a.Name == W.ins || a.Name == W.del) == true;
        if (IrFieldCodeLayout.Changes(left, paragraph) is not { } pairs ||
            !pairs.Select(pair => new IrFieldCodeChange(pair.Left?.InstructionText, pair.Right?.InstructionText)).SequenceEqual(expected) ||
            pairs.Any(pair => new[] { pair.Right!.Begin, pair.Right.Separate, pair.Right.End }.Concat(pair.Right.Instruction).Any(Revised)))
            return false;

        // The field's runs, a simple field first written in run form in place: begin, instruction, separator, result, end.
        // The simple field leaves the tree, so its result is moved, not copied, and takes over the field's registration
        // for the relationship import: a picture or link in it stays the node whose id the import rewrites.
        List<XElement> RunForm(IrFieldCodeLayout.XmlField field)
        {
            if (!field.Simple)
                return new[] { field.Begin }.Concat(field.Instruction).Append(field.Separate!).Append(field.End!).ToList();
            state.KeepMediaRegistrationToCurrentChildren(field.Begin);
            var runs = ExpandFieldForRevision(field.Begin).ToList();
            foreach (var run in runs.Where(run => run.Parent is not null))
                run.Remove();
            field.Begin.ReplaceWith(runs);
            return runs;
        }
        static List<XElement> Plumbing(List<XElement> runs) => runs.Where(run => run.Elements().Any(e =>
            e.Name == W.fldChar || e.Name == W.instrText || e.Name == W.delInstrText)).ToList();
        // Each revision drawn here holds a field character or an instruction alone, the result text a separator's run
        // may hold left out, and is marked for NormalizeFieldsInRoot, which would otherwise lift it bare.
        XElement Track(XElement run, RevKind kind)
        {
            var revision = WrapRunLevel(run, kind, state);
            foreach (var copy in revision.Elements(W.r).Where(r => r.Element(W.fldChar) is not null))
                copy.Elements().Where(e => e.Name != W.rPr && e.Name != W.fldChar).Remove();
            revision.SetAttributeValue(FieldCodeChangeMark, "1");
            return revision;
        }
        // A separator's run that holds the start of the result too is split, the result going on in a run of its own
        // and taking the run's registration for the relationship import with it.
        XElement Split(XElement run)
        {
            var rest = run.Elements().Where(e => e.Name != W.rPr && e.Name != W.fldChar).ToList();
            if (run.Element(W.fldChar) is not null && rest.Count > 0)
            {
                state.KeepMediaRegistrationToCurrentChildren(run);
                rest.ForEach(e => e.Remove());
                run.AddAfterSelf(new XElement(W.r, run.Attributes(), run.Element(W.rPr) is { } rPr ? new XElement(rPr) : null, rest));
            }
            return run;
        }
        foreach (var (l, r) in pairs)
        {
            if (l is not null && r is not null)
            {
                var oldInstruction = l.Simple
                    ? new List<XElement> { new(W.r, new XElement(W.instrText, new XAttribute(XNamespace.Xml + "space", "preserve"), l.InstructionText)) }
                    : l.Instruction;
                var newInstruction = r.Simple ? RunForm(r).Where(run => run.Element(W.instrText) is not null).ToList() : r.Instruction;
                if (oldInstruction.Count == 0 || newInstruction.Count == 0)
                    return false;
                newInstruction[0].AddBeforeSelf(oldInstruction.Select(run => Track(run, RevKind.Del)));
                newInstruction.ForEach(run => run.ReplaceWith(Track(run, RevKind.Ins)));
            }
            else
                Plumbing(RunForm(r!)).ForEach(run => Split(run).ReplaceWith(Track(run, RevKind.Ins)));
        }
        // Each view must read as its document does, or the pair is drawn whole. The drawn paragraph starts from the revision's bookmark and comment marks, which the passes after rendering
        // reconcile with the original's; it moves none of them, so Reject All is checked without them.
        return IrFieldCodeLayout.ViewShape(paragraph, accept: true, marks: true).SequenceEqual(IrFieldCodeLayout.ViewShape(right, accept: true, marks: true)) &&
            IrFieldCodeLayout.ViewShape(paragraph, accept: false, marks: false).SequenceEqual(IrFieldCodeLayout.ViewShape(left, accept: false, marks: false));
    }

    /// <summary>
    /// Preserve an aligned paragraph's old automatic-list marker when its resolved label changed because an
    /// insertion, deletion or move elsewhere in the list shifted the counter. The reader has already resolved
    /// both labels against their own packages; carrying the LEFT label in native <c>w:numberingChange</c>
    /// metadata lets tracked-change renderers expose the otherwise invisible cascade while the current
    /// <c>w:numPr</c> continues to produce the RIGHT label.
    /// </summary>
    private static void StampResolvedNumberingChange(
        XElement paragraph,
        string? leftAnchor,
        string? rightAnchor,
        RenderState state)
    {
        if (ResolveBlock(leftAnchor, state.Left) is not IrParagraph left ||
            ResolveBlock(rightAnchor, state.RightSource) is not IrParagraph right ||
            left.List is null || right.List is null ||
            string.IsNullOrEmpty(left.ResolvedListMarker) ||
            string.IsNullOrEmpty(right.ResolvedListMarker) ||
            string.Equals(left.ResolvedListMarker, right.ResolvedListMarker, StringComparison.Ordinal))
            return;

        // The live paragraph names its list itself whether or not the marker is written: a list its style numbers
        // reaches the revised document's instance of it, such as a restart, through this reference (issue #1955), so
        // the accepted numbering cannot depend on an option that only governs the marker.
        var properties = paragraph.Element(W.pPr);
        if (state.Settings.TrackParagraphFormatChanges && properties?.Element(W.numPr) is null &&
            properties?.Element(W.pPrChange) is null)
        {
            // A style can switch lists without changing the paragraph XML. Archive the inherited properties
            // before adding a direct reference, even when the new id needs no translation on import.
            var original = SourceElement(leftAnchor, state.Left)?.Element(W.pPr);
            var history = new XElement(W.pPrChange, state.RevisionAttributes(), StripUnids(PPrForCompare(original)));
            if (properties is null)
                paragraph.AddFirst(new XElement(W.pPr, history));
            else
                properties.Add(history);
        }
        if (!state.Settings.TrackNumberingChanges)
            ExplicitNumbering(paragraph, right.List);
        else
            StampOriginalNumberingMarker(paragraph, right.List, left.ResolvedListMarker, state);
    }

    /// <summary>
    /// Add the standard previous-number marker to a paragraph. Style-inherited lists need an explicit
    /// <c>w:numPr</c> materialized first: a bare <c>w:numberingChange</c> would shadow the style's numbering
    /// without providing a numId, causing the paragraph to stop being a list item during conversion.
    /// </summary>
    private static void StampOriginalNumberingMarker(
        XElement paragraph,
        IrListInfo list,
        string originalMarker,
        RenderState state)
    {
        // The one writer of w:numberingChange, so the opt-out (issue #842) is decided here for every caller.
        if (!state.Settings.TrackNumberingChanges)
            return;
        var numPr = ExplicitNumbering(paragraph, list);
        numPr.Elements(W.numberingChange).Remove();
        var numberingChange = new XElement(W.numberingChange,
            state.RevisionAttributes(),
            new XAttribute(W.original, NumberingChangeOriginal(originalMarker)));
        var insertedNumbering = numPr.Element(W.ins);
        if (insertedNumbering is null)
            numPr.Add(numberingChange);
        else
            insertedNumbering.AddBeforeSelf(numberingChange);
    }

    /// <summary>The paragraph's own <c>w:numPr</c>, written naming <paramref name="list"/> when the paragraph takes its
    /// numbering from a style.</summary>
    private static XElement ExplicitNumbering(XElement paragraph, IrListInfo list)
    {
        var pPr = paragraph.Element(W.pPr);
        if (pPr is null)
        {
            pPr = new XElement(W.pPr);
            paragraph.AddFirst(pPr);
        }

        var numPr = pPr.Element(W.numPr);
        if (numPr is null)
        {
            numPr = new XElement(W.numPr,
                new XElement(W.ilvl, new XAttribute(W.val, list.Ilvl)),
                new XElement(W.numId, new XAttribute(W.val, list.NumId)));
            InsertPPrChildInSchemaOrder(pPr, numPr);
        }
        return numPr;
    }

    /// <summary>
    /// The schema's cap on <c>w:numberingChange/@w:original</c> (CT_TrackChangeNumbering: <c>xsd:string</c>,
    /// <c>maxLength 15</c>).
    /// </summary>
    private const int NumberingChangeOriginalMaxLength = 15;

    /// <summary>
    /// The value to store in <c>w:numberingChange/@w:original</c> for a list item that displayed
    /// <paramref name="label"/>. Word stores the displayed label itself (<c>"1)"</c>), and the redline HTML
    /// renderer shows the stored value as the deleted old marker, so a label that fits is stored unchanged.
    /// A longer one — a spelled-out number ("Three thousand five hundred"), a letter-repeated one, a long
    /// <c>w:lvlText</c> — keeps its first 14 characters plus an ellipsis, so the value stays schema-valid and
    /// the old marker still reads as its recognisable beginning, visibly shortened (issue #861). A surrogate
    /// pair straddling the cut is dropped whole.
    /// </summary>
    internal static string NumberingChangeOriginal(string label)
    {
        if (label.Length <= NumberingChangeOriginalMaxLength)
            return label;

        int keep = NumberingChangeOriginalMaxLength - 1;
        if (char.IsHighSurrogate(label[keep - 1]))
            keep--;
        return label[..keep] + "\u2026";
    }

    private static void InsertPPrChildInSchemaOrder(XElement pPr, XElement child)
    {
        int childIndex = Array.IndexOf(StylePPrChildOrder, child.Name.LocalName);
        XElement? predecessor = null;
        foreach (var existing in pPr.Elements())
        {
            int existingIndex = Array.IndexOf(StylePPrChildOrder, existing.Name.LocalName);
            if (existingIndex >= 0 && existingIndex < childIndex)
                predecessor = existing;
            else if (existingIndex >= childIndex)
                break;
        }

        if (predecessor is null)
            pPr.AddFirst(child);
        else
            predecessor.AddAfterSelf(child);
    }

    /// <summary>
    /// Build the run-level content for one token diff over explicit token lists / run models — shared by
    /// <see cref="RenderModifiedParagraph"/> (whole-paragraph diff) and the M2.6 split/merge segment
    /// rendering (slice diffs). Token spans index the GIVEN lists; char spans resolve through the tokens'
    /// own absolute StartChar/EndChar, so a SLICE of a paragraph's token list (which retains the source
    /// paragraph's char positions) composes with the full paragraph's <see cref="SourceRunModel"/> unchanged.
    /// </summary>
    /// <summary>
    /// Re-anchor a narrowly provable ambiguous whitespace match, then rearrange a paragraph's token ops into
    /// Word's replace-region grammar (the token-level analogue
    /// of <see cref="RenderBlockOpsWordShaped"/>): a maximal run of Insert/Delete ops separated only by
    /// WHITESPACE Equal ops renders as ONE inserted region (all right-side tokens, interior whitespace
    /// included) followed by ONE deleted region (all left-side tokens likewise) — Word writes
    /// "Heading <ins>2 Center</ins><del>1 Style</del> Demo", never per-word del/ins alternation.
    /// Interior whitespace Equals are CONVERTED to an Insert op over their right span plus a Delete op
    /// over their left span, so accept still yields exactly the right bytes and reject the left bytes
    /// (each side's raw text is emitted from its own source; per-side span tiling is preserved — the
    /// converted ops carry an empty span on the opposite side). Pure-insert or pure-delete runs, and
    /// any Equal that is non-whitespace or zero-width passes through untouched. A format-changing separator
    /// normally acts as interior glue too. Before that grouping, however, a bounded normalization repairs the
    /// one ambiguous shape in which Myers matched the WRONG repeated whitespace token: an isolated space is
    /// paired before left- or right-only text even though an identical space immediately precedes the next
    /// retained word on both sides. The normalizer moves that match to the retained-word boundary, so it becomes
    /// a format change instead of a synthetic insertion/deletion. The caller additionally restricts this to
    /// paragraphs made solely of direct text runs, so a transparent field/container boundary cannot be moved.
    /// This is intentionally render-only: it never changes the edit script, token differ, or revision-list
    /// projection.
    /// </summary>
    private static List<IrTokenOp> CoalesceTokenOpsWordShaped(
        IReadOnlyList<IrTokenOp> ops,
        IReadOnlyList<IrDiffToken> leftTokens, IReadOnlyList<IrDiffToken> rightTokens,
        IrFormatComparison formatComparison,
        SourceRunModel leftRuns, SourceRunModel rightRuns)
    {
        // A relocated span (issue #888) is drawn exactly where the pairer placed it: it is a boundary the
        // word-shaped regrouping below never reaches across, so each stretch between relocated spans is
        // shaped on its own and the relocated spans keep their extent and their relocation id.
        if (ops.Any(o => o.RelocationGroupId is not null))
        {
            var shaped = new List<IrTokenOp>(ops.Count);
            int start = 0;
            for (int k = 0; k <= ops.Count; k++)
            {
                if (k < ops.Count && ops[k].RelocationGroupId is null)
                    continue;
                if (k > start)
                    shaped.AddRange(CoalesceTokenOpsWordShaped(
                        ops.Skip(start).Take(k - start).ToList(), leftTokens, rightTokens, formatComparison,
                        leftRuns, rightRuns));
                if (k < ops.Count)
                    shaped.Add(ops[k]);
                start = k + 1;
            }
            return shaped;
        }

        ops = SplitAtSpellingDifferences(ops, leftTokens, rightTokens);

        // Re-pairing an otherwise transparent token match is safe only when both source paragraphs
        // are ordinary direct text runs. Fields, content controls, hyperlinks, revision containers,
        // and zero-width inline plumbing are deliberately transparent to the tokenizer, but their
        // source ownership cannot be reconstructed from token provenance after moving a boundary.
        // Keep those paragraphs on the normal projection path.
        IReadOnlyList<IrTokenOp> projectedOps =
            leftRuns.SupportsWhitespaceReanchoring && rightRuns.SupportsWhitespaceReanchoring
                ? ReanchorAmbiguousWhitespaceMatches(ops, leftTokens, rightTokens, formatComparison)
                : ops;

        // Interior separator: an Equal OR FormatChanged span whose raw text is pure whitespace on
        // both sides. FormatChanged qualifies because when the two sides' run formats differ (a
        // formatting-change rewrite), every separator space between replaced words is a
        // FormatChanged span, not Equal — excluding it re-fragments the replacement into the
        // word-by-word zip this pass exists to remove. The conversion emits each side's own bytes
        // AND formatting (right space as w:ins, left space as w:del), so it is exact by construction.
        bool IsInteriorWhitespaceSeparator(IrTokenOp op)
        {
            if (op.Kind != IrTokenOpKind.Equal && op.Kind != IrTokenOpKind.FormatChanged)
                return false;
            var l = RawSpanText(leftTokens, op.LeftStart, op.LeftEnd);
            var r = RawSpanText(rightTokens, op.RightStart, op.RightEnd);
            return l.Length > 0 && r.Length > 0 &&
                   string.IsNullOrWhiteSpace(l) && string.IsNullOrWhiteSpace(r);
        }

        var result = new List<IrTokenOp>(projectedOps.Count);
        int i = 0;
        while (i < projectedOps.Count)
        {
            if (projectedOps[i].Kind != IrTokenOpKind.Insert && projectedOps[i].Kind != IrTokenOpKind.Delete)
            {
                result.Add(projectedOps[i]);
                i++;
                continue;
            }
            // Grow the window over changed ops and interior whitespace Equals; it must END changed.
            int lastChanged = i;
            int j = i + 1;
            while (j < projectedOps.Count)
            {
                if (projectedOps[j].Kind is IrTokenOpKind.Insert or IrTokenOpKind.Delete)
                {
                    lastChanged = j;
                    j++;
                }
                else if (IsInteriorWhitespaceSeparator(projectedOps[j]))
                {
                    j++;   // tentatively interior; trimmed below if nothing changed follows
                }
                else
                {
                    break;
                }
            }
            var group = new List<IrTokenOp>();
            for (int k = i; k <= lastChanged; k++)
                group.Add(projectedOps[k]);
            i = lastChanged + 1;

            var hasIns = group.Any(g => g.Kind == IrTokenOpKind.Insert);
            var hasDel = group.Any(g => g.Kind == IrTokenOpKind.Delete);
            if (!hasIns || !hasDel)
            {
                result.AddRange(group);
                continue;
            }
            foreach (var g in group)
            {
                if (g.Kind == IrTokenOpKind.Insert)
                    result.Add(g);
                else if (g.Kind is IrTokenOpKind.Equal or IrTokenOpKind.FormatChanged)
                    result.Add(new IrTokenOp(IrTokenOpKind.Insert, g.LeftStart, g.LeftStart, g.RightStart, g.RightEnd));
            }
            foreach (var g in group)
            {
                if (g.Kind == IrTokenOpKind.Delete)
                    result.Add(g);
                else if (g.Kind is IrTokenOpKind.Equal or IrTokenOpKind.FormatChanged)
                    result.Add(new IrTokenOp(IrTokenOpKind.Delete, g.LeftStart, g.LeftEnd, g.RightStart, g.RightStart));
            }
        }
        return result;
    }

    /// <summary>
    /// Matched words can still be spelled differently: the comparison reads a no-break space as a space and, when
    /// asked, ignores case. The redline has to give back each document's own spelling, so the tokens that differ
    /// become an insertion and a deletion here. The matched text around them stays matched (issue #2033), and every
    /// Equal or FormatChanged op returned has the same text on both sides.
    /// </summary>
    private static List<IrTokenOp> SplitAtSpellingDifferences(
        IReadOnlyList<IrTokenOp> ops, IReadOnlyList<IrDiffToken> leftTokens, IReadOnlyList<IrDiffToken> rightTokens)
    {
        var result = new List<IrTokenOp>(ops.Count);
        foreach (var op in ops)
        {
            if (op.Kind is not (IrTokenOpKind.Equal or IrTokenOpKind.FormatChanged))
            {
                result.Add(op);
                continue;
            }
            // Matched tokens pair one to one, so the two sides are walked together.
            bool SameSpelling(int i) => string.Equals(
                leftTokens[op.LeftStart + i].Text, rightTokens[op.RightStart + i].Text, StringComparison.Ordinal);
            for (int start = 0, end; start < op.LeftLength; start = end)
            {
                bool same = SameSpelling(start);
                for (end = start + 1; end < op.LeftLength && SameSpelling(end) == same; end++) { }
                int left = op.LeftStart + start, right = op.RightStart + start, length = end - start;
                if (same)
                    result.Add(op with { LeftStart = left, LeftEnd = left + length, RightStart = right, RightEnd = right + length });
                else
                {
                    result.Add(new IrTokenOp(IrTokenOpKind.Insert, left, left, right, right + length));
                    result.Add(new IrTokenOp(IrTokenOpKind.Delete, left, left + length, right + length, right + length));
                }
            }
        }
        return result;
    }

    /// <summary>
    /// Normalizes the one whitespace-alignment ambiguity which is visible in Word-compare output.  The tokenizer
    /// intentionally represents every separator as its own token; when a replacement has no shared prefix,
    /// Myers may therefore match its first repeated space instead of the space immediately before a retained
    /// suffix word.  For example, it can pair the first spaces in
    /// <c>"Subtitle Style Demo"</c> / <c>"Superscript Demo"</c>, leaving the second left space deleted.  Word
    /// instead retains <c>" Demo"</c>.  That difference matters when formatting changes: grouping the early
    /// <c>FormatChanged</c> space below otherwise creates a visible inserted+deleted space pair.
    ///
    /// The proof gate is deliberately strict: exactly one ASCII-space separator must be matched;
    /// only unilateral delete (or mirror insert) ops may lie before the next raw-identical WORD anchor; and an
    /// identical separator must sit immediately before that anchor on the unilateral side.  Thus the operation
    /// re-tiles the same left/right token ranges without changing their text, and it cannot cross a hyperlink,
    /// NBSP-vs-space normalization, punctuation, or zero-width atom boundary.  This is a markup-projection
    /// normalization only; <see cref="IrTokenDiffer"/> and the persisted edit script remain byte-for-byte as
    /// produced by the diff engine.
    /// </summary>
    private static List<IrTokenOp> ReanchorAmbiguousWhitespaceMatches(
        IReadOnlyList<IrTokenOp> ops,
        IReadOnlyList<IrDiffToken> leftTokens, IReadOnlyList<IrDiffToken> rightTokens,
        IrFormatComparison formatComparison)
    {
        var normalized = new List<IrTokenOp>(ops.Count);
        for (int i = 0; i < ops.Count; i++)
        {
            if (TryReanchorWhitespaceToFollowingWordOnLeft(
                    ops, i, leftTokens, rightTokens, formatComparison,
                    out var consumedThrough, out var replacement) ||
                TryReanchorWhitespaceToFollowingWordOnRight(
                    ops, i, leftTokens, rightTokens, formatComparison,
                    out consumedThrough, out replacement))
            {
                normalized.AddRange(replacement);
                i = consumedThrough;
                continue;
            }

            normalized.Add(ops[i]);
        }
        return normalized;
    }

    /// <summary>
    /// Left-side form of the ambiguity: a whitespace match is followed only by deleted left tokens before the
    /// next retained word.  Re-pair the right whitespace with the identical left whitespace directly before
    /// that word, and fold the former left whitespace into the deletion range.
    /// </summary>
    private static bool TryReanchorWhitespaceToFollowingWordOnLeft(
        IReadOnlyList<IrTokenOp> ops, int matchIndex,
        IReadOnlyList<IrDiffToken> leftTokens, IReadOnlyList<IrDiffToken> rightTokens,
        IrFormatComparison formatComparison,
        out int consumedThrough, out List<IrTokenOp> replacement)
    {
        consumedThrough = -1;
        replacement = new List<IrTokenOp>();
        var match = ops[matchIndex];
        if (!IsSingleRawWhitespaceMatch(match, leftTokens, rightTokens))
            return false;

        int leftCursor = match.LeftEnd;
        int rightCursor = match.RightEnd;
        int anchorIndex = matchIndex + 1;
        while (anchorIndex < ops.Count && ops[anchorIndex].Kind == IrTokenOpKind.Delete)
        {
            var deleted = ops[anchorIndex];
            if (deleted.LeftStart != leftCursor || deleted.RightStart != rightCursor ||
                deleted.RightEnd != rightCursor)
                return false;
            leftCursor = deleted.LeftEnd;
            anchorIndex++;
        }

        if (anchorIndex == matchIndex + 1 || anchorIndex >= ops.Count)
            return false;
        var anchor = ops[anchorIndex];
        if (anchor.LeftStart != leftCursor || anchor.RightStart != rightCursor ||
            !IsRawEqualWordAnchor(anchor, leftTokens, rightTokens))
            return false;

        int retainedLeftSpace = anchor.LeftStart - 1;
        if (retainedLeftSpace < match.LeftEnd ||
            !SameRawWhitespaceToken(leftTokens[retainedLeftSpace], rightTokens[match.RightStart]))
            return false;

        // The old left match plus its intervening deleted content become one deletion; the whitespace directly
        // before the retained suffix becomes a freshly classified Equal/FormatChanged span.
        replacement.Add(new IrTokenOp(IrTokenOpKind.Delete,
            match.LeftStart, retainedLeftSpace, match.RightStart, match.RightStart));
        AppendReclassifiedWhitespaceAndAnchor(replacement,
            retainedLeftSpace, match.RightStart, anchor,
            leftTokens, rightTokens, formatComparison);
        consumedThrough = anchorIndex;
        return true;
    }

    /// <summary>
    /// Mirror of <see cref="TryReanchorWhitespaceToFollowingWordOnLeft"/>: a whitespace match is followed only
    /// by inserted right tokens before the next retained word.  Re-pair the left whitespace with the identical
    /// right whitespace directly before that word and fold the former right whitespace into the insertion.
    /// </summary>
    private static bool TryReanchorWhitespaceToFollowingWordOnRight(
        IReadOnlyList<IrTokenOp> ops, int matchIndex,
        IReadOnlyList<IrDiffToken> leftTokens, IReadOnlyList<IrDiffToken> rightTokens,
        IrFormatComparison formatComparison,
        out int consumedThrough, out List<IrTokenOp> replacement)
    {
        consumedThrough = -1;
        replacement = new List<IrTokenOp>();
        var match = ops[matchIndex];
        if (!IsSingleRawWhitespaceMatch(match, leftTokens, rightTokens))
            return false;

        int leftCursor = match.LeftEnd;
        int rightCursor = match.RightEnd;
        int anchorIndex = matchIndex + 1;
        while (anchorIndex < ops.Count && ops[anchorIndex].Kind == IrTokenOpKind.Insert)
        {
            var inserted = ops[anchorIndex];
            if (inserted.LeftStart != leftCursor || inserted.LeftEnd != leftCursor ||
                inserted.RightStart != rightCursor)
                return false;
            rightCursor = inserted.RightEnd;
            anchorIndex++;
        }

        if (anchorIndex == matchIndex + 1 || anchorIndex >= ops.Count)
            return false;
        var anchor = ops[anchorIndex];
        if (anchor.LeftStart != leftCursor || anchor.RightStart != rightCursor ||
            !IsRawEqualWordAnchor(anchor, leftTokens, rightTokens))
            return false;

        int retainedRightSpace = anchor.RightStart - 1;
        if (retainedRightSpace < match.RightEnd ||
            !SameRawWhitespaceToken(leftTokens[match.LeftStart], rightTokens[retainedRightSpace]))
            return false;

        replacement.Add(new IrTokenOp(IrTokenOpKind.Insert,
            match.LeftStart, match.LeftStart, match.RightStart, retainedRightSpace));
        AppendReclassifiedWhitespaceAndAnchor(replacement,
            match.LeftStart, retainedRightSpace, anchor,
            leftTokens, rightTokens, formatComparison);
        consumedThrough = anchorIndex;
        return true;
    }

    /// <summary>Add the re-paired whitespace under the engine's normal format policy, then retain the original
    /// word anchor as a separate span.  Keeping the source boundary is essential: a re-paired whitespace token
    /// can have different old/new run properties from the following retained word, and a single rPrChange cannot
    /// represent both reject-side formats.</summary>
    private static void AppendReclassifiedWhitespaceAndAnchor(
        List<IrTokenOp> sink, int leftSpace, int rightSpace, IrTokenOp anchor,
        IReadOnlyList<IrDiffToken> leftTokens, IReadOnlyList<IrDiffToken> rightTokens,
        IrFormatComparison formatComparison)
    {
        var whitespaceKind = IrModeledFormat.RunFormatEqual(
            leftTokens[leftSpace].Format, rightTokens[rightSpace].Format, formatComparison)
            ? IrTokenOpKind.Equal
            : IrTokenOpKind.FormatChanged;
        var whitespace = new IrTokenOp(whitespaceKind,
            leftSpace, leftSpace + 1, rightSpace, rightSpace + 1);
        sink.Add(whitespace);

        sink.Add(anchor);
    }

    private static bool IsSingleRawWhitespaceMatch(
        IrTokenOp op, IReadOnlyList<IrDiffToken> leftTokens, IReadOnlyList<IrDiffToken> rightTokens) =>
        (op.Kind is IrTokenOpKind.Equal or IrTokenOpKind.FormatChanged) &&
        op.LeftEnd == op.LeftStart + 1 && op.RightEnd == op.RightStart + 1 &&
        SameRawWhitespaceToken(leftTokens[op.LeftStart], rightTokens[op.RightStart]);

    /// <summary>The following retained anchor must be a raw-identical lexical word, rather than a punctuation,
    /// normalized NBSP/case match, hyperlink-context mismatch, or zero-width atom.  Those cases stay on the
    /// original engine projection.</summary>
    private static bool IsRawEqualWordAnchor(
        IrTokenOp op, IReadOnlyList<IrDiffToken> leftTokens, IReadOnlyList<IrDiffToken> rightTokens)
    {
        if (op.Kind is not (IrTokenOpKind.Equal or IrTokenOpKind.FormatChanged) ||
            op.LeftStart >= op.LeftEnd || op.RightStart >= op.RightEnd)
            return false;
        var left = leftTokens[op.LeftStart];
        var right = rightTokens[op.RightStart];
        return left.Kind == IrDiffTokenKind.Word && right.Kind == IrDiffTokenKind.Word &&
               left.MatchKey == right.MatchKey &&
               string.Equals(left.Text, right.Text, StringComparison.Ordinal);
    }

    private static bool SameRawWhitespaceToken(IrDiffToken left, IrDiffToken right) =>
        left.Kind == IrDiffTokenKind.Separator && right.Kind == IrDiffTokenKind.Separator &&
        left.Text == " " && right.Text == " " &&
        left.MatchKey == right.MatchKey &&
        string.Equals(left.Text, right.Text, StringComparison.Ordinal);

    /// <summary>
    /// Walk the simple fields of every side as their run-based equivalent when a changed span on any side
    /// reaches inside one (<see cref="SourceRunModel.EditReachesSimpleField"/>). A cached-result edit is then
    /// tracked inside the field, which keeps its code and state once, as the reference application's own
    /// comparison writes it. Every side expands, so the field characters pair across the views as a run-based
    /// field's do. A simple field no edit reaches keeps its source form.
    /// </summary>
    private static void ExpandSimpleFieldsUnderEdits(
        params (SourceRunModel Runs, IEnumerable<(int Start, int End)> Changed)[] sides)
    {
        if (sides.Any(side => side.Runs.EditReachesSimpleField(side.Changed)))
            foreach (var side in sides)
                side.Runs.ExpandSimpleFields();
    }

    private static List<XElement> BuildTokenOpContent(
        IrTokenDiff tokenDiff,
        IReadOnlyList<IrDiffToken> leftTokens, IReadOnlyList<IrDiffToken> rightTokens,
        SourceRunModel leftRuns, SourceRunModel rightRuns, RenderState state,
        bool syncSourceBoundaries = false, ComposedMarkerPlan? composedMarkers = null)
    {
        var content = new List<XElement>();

        void AddStableSpan(XElement runLevel)
        {
            state.RegisterMediaReferences(runLevel);
            content.Add(runLevel);
        }

        var ops = CoalesceTokenOpsWordShaped(
            tokenDiff.Ops, leftTokens, rightTokens, state.Settings.FormatComparison,
            leftRuns, rightRuns).ToList();
        if (leftRuns.HasSimpleFields || rightRuns.HasSimpleFields)
        {
            var changed = ops.Where(op => op.Kind != IrTokenOpKind.Equal).ToList();
            ExpandSimpleFieldsUnderEdits(
                (leftRuns, changed.Select(op => LeftSpanPositions(leftTokens, op))),
                (rightRuns, changed.Select(op => RightSpanPositions(rightTokens, op))));
        }

        // The field characters both sides of a paired paragraph carry are emitted once each, where both sides
        // reach them (issue #1165); see SyncSourceBoundaries. The other callers render one reviewer's ops at a time.
        List<List<SourceBoundaryStep>>[]? fieldCharactersBefore = null;
        if (syncSourceBoundaries)
            ops = SyncSourceBoundaries(ops, leftTokens, rightTokens, leftRuns, rightRuns, out fieldCharactersBefore);

        void EmitSourceBoundariesBefore(int opIndex) =>
            content.AddRange(EmitSourceBoundaries(fieldCharactersBefore?[opIndex], leftRuns, rightRuns, state));

        for (int opIndex = 0; opIndex < ops.Count; opIndex++)
        {
            EmitSourceBoundariesBefore(opIndex);
            var tokenOp = ops[opIndex];
            switch (tokenOp.Kind)
            {
                case IrTokenOpKind.Equal:
                case IrTokenOpKind.FormatChanged:
                {
                    // Right-side runs as-is: both sides have the same text here (see SplitAtSpellingDifferences).
                    var (rs, re) = RightSpanPositions(rightTokens, tokenOp);
                    var (ls, le) = LeftSpanPositions(leftTokens, tokenOp);
                    // Keys of the markers the right-only rendering below emits: they stand in for the left copies of
                    // the same markers in this span, which no later left-side op may then emit again.
                    var representedMarkers = new HashSet<string>(StringComparer.Ordinal);
                    List<XElement> StableSlice(int start, int end)
                    {
                        if (composedMarkers is not null)
                            return composedMarkers.Slice(start, end, rightRuns, state);
                        if (!leftRuns.HasRangeMarkers && !rightRuns.HasRangeMarkers)
                            return rightRuns.Slice(start, end);
                        var result = new List<XElement>();
                        int cursor = start;
                        void TakeRight(int to)
                        {
                            result.AddRange(rightRuns.Slice(cursor, to));
                            representedMarkers.UnionWith(rightRuns.LastEmittedMarkerKeys);
                            cursor = to;
                        }
                        var removed = leftRuns.UnrepresentedMarkers(ls + start - rs, ls + end - rs,
                            rightRuns.MarkerKeysBetween(0, int.MaxValue))
                            .Select(group => (Position: rs + group.Key - ls, Source: leftRuns, Kind: RevKind.Del, Members: group.ToList()));
                        var added = rightRuns.UnrepresentedMarkers(start, end, leftRuns.MarkerKeysBetween(0, int.MaxValue))
                            .Select(group => (Position: group.Key, Source: rightRuns, Kind: RevKind.Ins, Members: group.ToList()));
                        var endpoints = removed.Concat(added).OrderBy(group => group.Position).ToList();
                        foreach (var endpoint in endpoints) endpoint.Source.WithholdSourceBoundary(endpoint.Members);
                        foreach (var endpoint in endpoints)
                        {
                            if (cursor < endpoint.Position) TakeRight(endpoint.Position);
                            foreach (var marker in endpoint.Source.EmitSourceBoundary(endpoint.Members))
                                result.AddRange(WrapOneSidedMarker(marker, endpoint.Kind, state));
                        }
                        TakeRight(end);
                        return result;
                    }
                    if (tokenOp.Kind == IrTokenOpKind.FormatChanged)
                    {
                        var stamped = FormatChangedRuns(leftRuns, ls, le, rs, re, (start, end) =>
                        {
                            var subSpan = StableSlice(start, end);
                            representedMarkers.UnionWith(rightRuns.LastEmittedMarkerKeys);
                            return subSpan;
                        }, state);
                        foreach (var r in stamped)
                            AddStableSpan(r);
                    }
                    else
                    {
                        var span = StableSlice(rs, re);
                        representedMarkers.UnionWith(rightRuns.LastEmittedMarkerKeys);
                        foreach (var r in span)
                            AddStableSpan(r);
                    }
                    leftRuns.ClaimRepresented(ls, le, representedMarkers);
                    break;
                }
                case IrTokenOpKind.Insert:
                {
                    var (s, e) = RightSpanPositions(rightTokens, tokenOp);
                    var arrival = RelocatedSpanName(tokenOp, state);
                    var range = arrival is null ? default : CreateMoveRange(isFrom: false, arrival, state);
                    if (arrival is not null)
                        content.Add(range.Start);
                    foreach (var r in rightRuns.Slice(s, e))
                        content.AddRange(WrapFieldAware(r, arrival is null ? RevKind.Ins : RevKind.MoveTo, state));   // registers media on its clone
                    if (arrival is not null)
                        content.Add(range.End);
                    break;
                }
                case IrTokenOpKind.Delete:
                {
                    var (s, e) = LeftSpanPositions(leftTokens, tokenOp);
                    var departure = RelocatedSpanName(tokenOp, state);
                    var range = departure is null ? default : CreateMoveRange(isFrom: true, departure, state);
                    if (departure is not null)
                        content.Add(range.Start);
                    foreach (var r in leftRuns.Slice(s, e))
                        content.AddRange(WrapFieldAware(r, departure is null ? RevKind.Del : RevKind.MoveFrom, state));
                    if (departure is not null)
                        content.Add(range.End);
                    break;
                }
            }
        }
        EmitSourceBoundariesBefore(ops.Count);

        return CoalesceAdjacentHyperlinks(content);
    }

    private sealed record SourceBoundarySource(IReadOnlyList<IrDiffToken> Tokens, SourceRunModel Runs, string? Author = null);

    /// <summary>
    /// Plan where each field character of a paired paragraph is emitted (issue #1165). A fine-rendered pair carries
    /// the same field characters on both sides (a field-structure difference replaces the paragraph whole), so the
    /// k-th <c>w:fldChar</c> of the original and the k-th of the revision are one character that both views keep.
    /// Its one copy belongs at the point of the redline where both sides have reached it: after every op that
    /// precedes it on either side and before every op that follows it on either side. The revision's copy is
    /// emitted there, bare, with its instruction runs, and both sides' copies are withheld from the ops' slices.
    /// <para>Left to the ops, a side's copy goes with whichever op slices that side at the character's position,
    /// and the two sides need not agree: an unchanged span ending at the revision's copy emitted it bare while a
    /// deletion spanning the original's copy emitted it again (two begins on reject), or an unchanged span holding
    /// the original's closing character emitted nothing on that side while an insertion carried the revision's
    /// (the end lost on reject). A deletion or insertion that spans the character's position is split there, and
    /// ops of the two sides are reordered stably so the ones before it come first.</para>
    /// <para>A character is left to the ops when no such point exists: an unchanged-text span holds it on one side
    /// but not at the same place on the other, a token straddles it, or a split would break a relocated span. A
    /// character strictly inside a span whose text is unchanged is also left to it: that span alone emits it, once,
    /// in place.</para>
    /// </summary>
    private static List<IrTokenOp> SyncSourceBoundaries(
        List<IrTokenOp> ops, IReadOnlyList<IrDiffToken> leftTokens, IReadOnlyList<IrDiffToken> rightTokens,
        SourceRunModel leftRuns, SourceRunModel rightRuns,
        out List<List<SourceBoundaryStep>>[]? emitBefore) =>
        SyncSourceBoundaries(ops, op => op, (_, op) => op, _ => 0, leftTokens, leftRuns,
            new Dictionary<int, SourceBoundarySource> { [0] = new(rightTokens, rightRuns) }, out emitBefore);

    // Every op keeps its source identity while the common field boundaries split and order it. A two-way
    // paragraph has one right source; a composed paragraph has a base source and each contributing reviewer.
    private static List<T> SyncSourceBoundaries<T>(
        List<T> entries, Func<T, IrTokenOp> operation, Func<T, IrTokenOp, T> replaceOperation,
        Func<T, int> sourceOf, IReadOnlyList<IrDiffToken> leftTokens, SourceRunModel leftRuns,
        IReadOnlyDictionary<int, SourceBoundarySource> sources,
        out List<List<SourceBoundaryStep>>[]? emitBefore)
    {
        emitBefore = null;
        var left = leftRuns.SourceBoundaries();
        var right = new Dictionary<int, List<SourceRunModel.SourceBoundary>>();
        bool compatibleFields = left is not null;
        foreach (var (source, model) in sources)
        {
            var characters = model.Runs.SourceBoundaries();
            compatibleFields &= left is not null && characters is not null &&
                left.Select(c => (c.Type, c.InInstruction, c.Field))
                    .SequenceEqual(characters.Select(c => (c.Type, c.InInstruction, c.Field))) &&
                left.All(c => !c.InInstruction);
            right[source] = characters ?? new();
        }
        if (!compatibleFields)
        {
            left = new();
            right = sources.ToDictionary(pair => pair.Key, _ => new List<SourceRunModel.SourceBoundary>());
        }
        left ??= new();

        // Shared endpoints are synchronization boundaries too. A bookmark after a replaced atom must
        // follow both its insertion and deletion, independent of which side the diff emits first. So must a comment
        // or bookmark that starts or ends at replaced text, such as a space spelled differently (#2033).
        if (leftRuns.HasAtomicContent || sources.Values.Any(source => source.Runs.HasAtomicContent) ||
            (sources.Count == 1 ? leftRuns.HasRangeMarkers : leftRuns.HasEmptyControls))
        {
            // A part of a split or merged paragraph places only the markers in it that no earlier part has written.
            static List<SourceRunModel.SourceBoundary> MarkersIn(
                SourceRunModel model, IReadOnlyList<IrDiffToken> tokens, List<SourceRunModel.SourceBoundary> fields) =>
                model.StandaloneMarkers(fields).Where(marker => !IsOutside(tokens, marker) && !model.IsClaimed(marker)).ToList();
            var leftMarkers = MarkersIn(leftRuns, leftTokens, left);
            var rightMarkers = right.ToDictionary(pair => pair.Key,
                pair => MarkersIn(sources[pair.Key].Runs, sources[pair.Key].Tokens, pair.Value));
            var common = leftMarkers.Select(marker => marker.Type)
                .Where(key => leftMarkers.Count(marker => marker.Type == key) == 1 &&
                    rightMarkers.Values.All(markers => markers.Count(marker => marker.Type == key) == 1))
                .Distinct().ToList();
            // A range that starts or ends inside a word is left to the ops: placing its other end alone would part the two.
            static string RangeOf(string type) => type[(type.IndexOf(':') + 1)..];
            var leftToOps = leftMarkers.Where(marker => SourceBoundaryTokenIndex(leftTokens, marker) < 0)
                .Concat(rightMarkers.SelectMany(pair => pair.Value.Where(marker =>
                    SourceBoundaryTokenIndex(sources[pair.Key].Tokens, marker) < 0)))
                .Select(marker => RangeOf(marker.Type)).ToHashSet();
            // So is one whose other end only one side has here.
            if (sources.Count == 1)
                leftToOps.UnionWith(leftMarkers.Concat(rightMarkers.Values.Single()).GroupBy(marker => marker.Type)
                    .Where(group => group.Count() == 1).Select(group => RangeOf(group.Key)));
            common.RemoveAll(key => leftToOps.Contains(RangeOf(key)));
            // A composed one-sided endpoint may share this gap with a common endpoint. Plan that
            // entire marker sequence together below, retaining its source order around the edit.
            // With two documents only an empty control is left to the ops there: placed alone, it would change places
            // with the other endpoint (#2040). Word's _GoBack does not count, as it is dropped.
            var shared = common.ToHashSet();
            bool SharesGap(List<SourceRunModel.SourceBoundary> markers, string key) => markers.Any(marker => marker.Type == key &&
                markers.Any(other => other.Position == marker.Position && !shared.Contains(other.Type) &&
                    (sources.Count > 1 || RangeOf(other.Type) != "bookmark:_GoBack")));
            common.RemoveAll(key => (sources.Count > 1 || RangeOf(key).StartsWith("control:", StringComparison.Ordinal)) &&
                (SharesGap(leftMarkers, key) || rightMarkers.Values.Any(markers => SharesGap(markers, key))));
            var ids = common.Select((key, index) => (key, index)).ToDictionary(item => item.key, item => -2 - item.index);
            var augmentedLeft = leftRuns.OrderBoundaries(left.Concat(leftMarkers
                .Where(marker => ids.ContainsKey(marker.Type)).Select(marker => marker with { Field = ids[marker.Type] })));
            var augmentedRight = right.ToDictionary(pair => pair.Key, pair => sources[pair.Key].Runs.OrderBoundaries(
                pair.Value.Concat(rightMarkers[pair.Key].Where(marker => ids.ContainsKey(marker.Type))
                    .Select(marker => marker with { Field = ids[marker.Type] }))));
            // Moved/crossing endpoints are handled by the bookmark reconciler, not paired by ordinal.
            if (augmentedRight.Values.All(boundaries => boundaries.Select(b => (b.Type, b.Field))
                    .SequenceEqual(augmentedLeft.Select(b => (b.Type, b.Field)))))
            {
                left = augmentedLeft;
                right = augmentedRight;
            }
        }
        if (left.Count == 0) return entries;

        var leftPoints = left.Select(character => SourceBoundaryTokenIndex(leftTokens, character)).ToArray();
        var rightPoints = right.ToDictionary(pair => pair.Key,
            pair => pair.Value.Select(character => SourceBoundaryTokenIndex(sources[pair.Key].Tokens, character)).ToArray());
        foreach (int k in Enumerable.Range(0, left.Count).Where(k => left[k].Type.Contains(":control:")))
            entries = entries.SelectMany(entry => SplitWhereTextCrossed(operation(entry), leftPoints[k], rightPoints[sourceOf(entry)][k])
                .Select(op => replaceOperation(entry, op))).ToList();
        var status = new int[left.Count]; // -1: unplaceable; -2: held by unchanged text; 0: placed here.
        var sole = sources.Count == 1 ? sources.Keys.First() : -1;
        for (int k = 0; k < left.Count; k++)
        {
            int lt = leftPoints[k];
            if (sources.Count == 1 && (lt < 0 || rightPoints[sole][k] < 0) &&
                left[k].CoreSignature == right[sole][k].CoreSignature &&
                HeldInPlaceByUnchangedSpan(entries.Select(operation).ToList(), leftTokens, sources[sole].Tokens,
                    left[k].Position, right[sole][k].Position))
            {
                status[k] = -2;
                continue;
            }
            static string NestedMarkers(SourceRunModel.SourceBoundary c) => string.Join(" ",
                c.Items.Where(item => item.Nested && !item.IsCore).Select(item => item.AfterFieldChar + item.Key));
            bool onPath = lt >= 0 && right.All(pair => rightPoints[pair.Key][k] >= 0 &&
                left[k].CoreSignature == pair.Value[k].CoreSignature &&
                NestedMarkers(left[k]) == NestedMarkers(pair.Value[k]));
            bool held = false;
            foreach (var entry in entries)
            {
                if (!onPath) break;
                var op = operation(entry);
                int source = sourceOf(entry), rt = rightPoints[source][k];
                bool hasLeft = op.LeftEnd > op.LeftStart, hasRight = op.RightEnd > op.RightStart;
                bool insideLeft = op.LeftStart < lt && lt < op.LeftEnd;
                bool insideRight = op.RightStart < rt && rt < op.RightEnd;
                if (hasLeft && hasRight)
                {
                    onPath = insideLeft || insideRight
                        ? insideLeft && insideRight && lt - op.LeftStart == rt - op.RightStart
                        : (op.LeftStart >= lt) == (op.RightStart >= rt);
                    held |= onPath && insideLeft && KeepsTextUnchanged(op, leftTokens, sources[source].Tokens);
                }
                else if (insideLeft || insideRight)
                    onPath = op.RelocationGroupId is null;
            }
            status[k] = !onPath ? -1 : held ? -2 : 0;
        }

        // Place a field whole or leave it to the existing slices; mixing ownership tears its envelope apart.
        var unplaceable = Enumerable.Range(0, left.Count).Where(k => status[k] == -1)
            .Select(k => left[k].Field).ToHashSet();
        var synced = Enumerable.Range(0, left.Count)
            .Where(k => status[k] == 0 && !unplaceable.Contains(left[k].Field)).ToList();
        if (synced.Count == 0) return entries;
        for (int j = 1; j < synced.Count; j++)
            if (leftPoints[synced[j]] < leftPoints[synced[j - 1]] ||
                rightPoints.Values.Any(points => points[synced[j]] < points[synced[j - 1]]))
                return entries;

        var split = new List<T>();
        foreach (var entry in entries)
        {
            var op = operation(entry);
            bool hasLeft = op.LeftEnd > op.LeftStart, hasRight = op.RightEnd > op.RightStart;
            var points = rightPoints[sourceOf(entry)];
            var cuts = synced.Select(k => hasLeft ? leftPoints[k] - op.LeftStart : points[k] - op.RightStart)
                .Where(offset => offset > 0 && offset < (hasLeft ? op.LeftLength : op.RightLength))
                .Distinct().OrderBy(offset => offset).ToList();
            int from = 0;
            foreach (var to in cuts.Append(hasLeft ? op.LeftLength : op.RightLength))
            {
                split.Add(cuts.Count == 0 ? entry : replaceOperation(entry, op with
                {
                    LeftStart = hasLeft ? op.LeftStart + from : op.LeftStart,
                    LeftEnd = hasLeft ? op.LeftStart + to : op.LeftEnd,
                    RightStart = hasRight ? op.RightStart + from : op.RightStart,
                    RightEnd = hasRight ? op.RightStart + to : op.RightEnd,
                }));
                from = to;
            }
        }
        int Follows(T entry)
        {
            var op = operation(entry);
            return synced.Count(k => op.LeftEnd > op.LeftStart
                ? op.LeftStart >= leftPoints[k] : op.RightStart >= rightPoints[sourceOf(entry)][k]);
        }
        var ordered = split.Select((entry, index) => (Entry: entry, Index: index, Follows: Follows(entry)))
            .OrderBy(entry => entry.Follows).ThenBy(entry => entry.Index).ToList();
        emitBefore = new List<List<SourceBoundaryStep>>[ordered.Count + 1];
        int emittedSource = sources.Count == 1 ? sole : -1;
        for (int j = 0; j < synced.Count; j++)
        {
            int k = synced[j];
            int slot = ordered.FindIndex(entry => entry.Follows > j);
            if (slot < 0) slot = ordered.Count;
            var placed = sources.Count == 1
                ? PlaceSourceBoundary(left[k], right[emittedSource][k]).Select(step => step with
                    { Source = step.FromLeft ? leftRuns : sources[emittedSource].Runs }).ToList()
                : PlaceComposedSourceBoundary(left[k], leftRuns,
                    right.ToDictionary(pair => pair.Key, pair => pair.Value[k]), sources);
            (emitBefore[slot] ??= new()).Add(placed);
            leftRuns.WithholdSourceBoundary(left[k].Members);
            foreach (var (source, model) in sources)
                model.Runs.WithholdSourceBoundary(right[source][k].Members);
        }
        return ordered.Select(entry => entry.Entry).ToList();
    }

    /// <summary>Matched text that is before a control in one document and after it in the other, often only a space, is
    /// deleted and inserted instead, so that the control can stay where each document has it. The points are the control's
    /// token positions, or -1.</summary>
    private static IEnumerable<IrTokenOp> SplitWhereTextCrossed(IrTokenOp op, int leftPoint, int rightPoint)
    {
        int left = Math.Clamp(leftPoint - op.LeftStart, 0, op.LeftLength), right = Math.Clamp(rightPoint - op.RightStart, 0, op.RightLength);
        if (leftPoint < 0 || rightPoint < 0 || op.Kind is not (IrTokenOpKind.Equal or IrTokenOpKind.FormatChanged) || left == right)
            return new[] { op };
        var (from, to) = (Math.Min(left, right), Math.Max(left, right));
        var (l, r) = (op.LeftStart, op.RightStart);
        return new[]
        {
            op with { LeftEnd = l + from, RightEnd = r + from },
            new IrTokenOp(IrTokenOpKind.Insert, l + from, l + from, r + from, r + to),
            new IrTokenOp(IrTokenOpKind.Delete, l + from, l + to, r + to, r + to),
            op with { LeftStart = l + to, RightStart = r + to },
        }.Where(part => part.LeftLength > 0 || part.RightLength > 0);
    }

    private static IEnumerable<XElement> EmitSourceBoundaries(List<List<SourceBoundaryStep>>? due,
        SourceRunModel leftRuns, SourceRunModel rightRuns, RenderState state,
        IReadOnlyList<IrDocument>? reviewers = null, IrDocument? baseIr = null)
    {
        if (due is null) yield break;
        foreach (var placed in due)
            foreach (var step in placed)
            {
                var saved = (state.AuthorOverride, state.RightSource, state.RightSourceId);
                if (step.Reviewer is { } reviewer && reviewers is not null && baseIr is not null)
                {
                    state.AuthorOverride = step.Author;
                    state.RightSource = reviewer < 0 ? baseIr : reviewers[reviewer];
                    state.RightSourceId = reviewer;
                }
                try
                {
                    foreach (var run in (step.Source ?? (step.FromLeft ? leftRuns : rightRuns)).EmitSourceBoundary(step.Members))
                        if (step.Kind is { } kind)
                        {
                            foreach (var marked in WrapOneSidedMarker(run, kind, state)) yield return marked;
                        }
                        else yield return run;
                }
                finally
                {
                    (state.AuthorOverride, state.RightSource, state.RightSourceId) = saved;
                }
            }
    }

    // Each two-way placement supplies its marker deltas in source order. Merge those deltas around the
    // base's shared field plumbing, retaining the reviewer on each insertion/deletion instead of emitting
    // another begin/instruction/separate for every reviewer who touches the paragraph.
    private static List<SourceBoundaryStep> PlaceComposedSourceBoundary(
        SourceRunModel.SourceBoundary left, SourceRunModel leftRuns,
        IReadOnlyDictionary<int, SourceRunModel.SourceBoundary> right,
        IReadOnlyDictionary<int, SourceBoundarySource> sources)
    {
        var removed = new Dictionary<XElement, int>();
        var inserted = new Dictionary<int, List<SourceBoundaryStep>>();
        var additions = new HashSet<(int Slot, string Key, bool After, int Occurrence)>();
        foreach (var (reviewer, character) in right.Where(pair => pair.Key >= 0))
        {
            int cursor = 0;
            var pending = new List<(SourceRunModel.SourceBoundaryItem Item, int Occurrence)>();
            var occurrences = new Dictionary<string, int>();
            void Flush(int slot)
            {
                foreach (var (item, occurrence) in pending)
                    if (additions.Add((slot, item.Key, item.AfterFieldChar, occurrence)))
                    {
                        if (!inserted.TryGetValue(slot, out var at)) inserted[slot] = at = new();
                        at.Add(new(false, new() { item.Element }, RevKind.Ins, sources[reviewer].Runs,
                            sources[reviewer].Author, reviewer));
                    }
                pending.Clear();
            }
            foreach (var step in PlaceSourceBoundary(left, character))
                foreach (var item in (step.FromLeft ? left : character).Items.Where(item => step.Members.Contains(item.Element)))
                {
                    if (step.Kind == RevKind.Ins)
                    {
                        int occurrence = occurrences.GetValueOrDefault(item.Key);
                        occurrences[item.Key] = occurrence + 1;
                        pending.Add((item, occurrence));
                        continue;
                    }
                    int at = Enumerable.Range(cursor, left.Items.Count - cursor).FirstOrDefault(index =>
                        step.FromLeft ? ReferenceEquals(left.Items[index].Element, item.Element)
                            : left.Items[index].Key == item.Key && left.Items[index].AfterFieldChar == item.AfterFieldChar, -1);
                    if (at < 0) continue; // A different segmentation of the unchanged instruction uses the base's runs.
                    Flush(at);
                    if (step.Kind == RevKind.Del) removed.TryAdd(left.Items[at].Element, reviewer);
                    cursor = at + 1;
                }
            Flush(left.Items.Count);
        }
        var result = new List<SourceBoundaryStep>();
        void Add(SourceBoundaryStep step)
        {
            if (result.Count > 0 && result[^1].Source == step.Source && result[^1].Kind == step.Kind &&
                result[^1].Reviewer == step.Reviewer)
                result[^1].Members.UnionWith(step.Members);
            else result.Add(step);
        }
        for (int index = 0; index <= left.Items.Count; index++)
        {
            if (inserted.TryGetValue(index, out var at)) foreach (var step in at) Add(step);
            if (index == left.Items.Count) break;
            var item = left.Items[index];
            bool deleted = removed.TryGetValue(item.Element, out int reviewer);
            Add(new(true, new() { item.Element }, deleted ? RevKind.Del : null, leftRuns,
                deleted ? sources[reviewer].Author : null, deleted ? reviewer : -1));
        }
        return result;
    }

    /// <summary>One step of what a placed field character emits, in order: source elements of one side, bare
    /// (<see cref="Kind"/> null: the revision's copy of the core and of the markers both sides carry) or as that
    /// side's own deletion or insertion (a marker only one side carries there).</summary>
    private sealed record SourceBoundaryStep(bool FromLeft, HashSet<XElement> Members, RevKind? Kind,
        SourceRunModel? Source = null, string? Author = null, int? Reviewer = null);

    /// <summary>The emission of one placed field character. Each side's elements before the <c>w:fldChar</c>, and
    /// those after it (its instruction runs and the markers after or among them), are matched in order by key (a
    /// longest common run; a bookmark by name, a comment endpoint by id, a proofing mark by type), and the two
    /// sequences are merged around the matches: a matched element is emitted once, the revision's copy, bare; a
    /// marker only the original carries there as a deletion, one only the revision carries as an insertion, each
    /// where it sits among the matched ones (the original's before the revision's). The revision's instruction
    /// runs are always emitted, the original's never (they are one instruction). A marker that is no content is
    /// dropped when only one side carries it: Word's <c>_GoBack</c> bookmark (the last edit position), as the
    /// unchanged spans drop it, and a rendered page break (a layout cache Word rewrites on save; inside a field
    /// code a deleted one would be lifted back out with the code's plumbing).</summary>
    private static List<SourceBoundaryStep> PlaceSourceBoundary(
        SourceRunModel.SourceBoundary left, SourceRunModel.SourceBoundary right)
    {
        var steps = new List<SourceBoundaryStep>();
        void Add(bool fromLeft, XElement element, RevKind? kind)
        {
            if (steps.Count > 0 && steps[^1].FromLeft == fromLeft && steps[^1].Kind == kind)
                steps[^1].Members.Add(element);
            else
                steps.Add(new SourceBoundaryStep(fromLeft, new HashSet<XElement> { element }, kind));
        }
        void OneSided(bool fromLeft, SourceRunModel.SourceBoundaryItem item)
        {
            if (item.IsCore)
            {
                if (!fromLeft)
                    Add(false, item.Element, null);   // the revision's instruction run (the original's is represented)
            }
            else if (!item.Key.EndsWith("bookmark:_GoBack", StringComparison.Ordinal) &&
                     !item.Key.StartsWith("lastRenderedPageBreak:", StringComparison.Ordinal))
                Add(fromLeft, item.Element, fromLeft ? RevKind.Del : RevKind.Ins);
        }

        foreach (var after in new[] { false, true })
        {
            var l = left.Items.Where(item => item.Element != left.Primary && item.AfterFieldChar == after).ToList();
            var r = right.Items.Where(item => item.Element != right.Primary && item.AfterFieldChar == after).ToList();
            var lengths = new int[l.Count + 1, r.Count + 1];
            for (int i = l.Count - 1; i >= 0; i--)
                for (int j = r.Count - 1; j >= 0; j--)
                    lengths[i, j] = l[i].Key == r[j].Key
                        ? lengths[i + 1, j + 1] + 1
                        : Math.Max(lengths[i + 1, j], lengths[i, j + 1]);
            int li = 0, rj = 0;
            while (li < l.Count || rj < r.Count)
            {
                if (li < l.Count && rj < r.Count && l[li].Key == r[rj].Key && lengths[li, rj] == lengths[li + 1, rj + 1] + 1)
                {
                    Add(false, r[rj].Element, null);
                    li++;
                    rj++;
                }
                else if (li < l.Count && (rj == r.Count || lengths[li + 1, rj] >= lengths[li, rj + 1]))
                    OneSided(true, l[li++]);
                else
                    OneSided(false, r[rj++]);
            }
            if (!after && right.Primary is { } primary)
                Add(false, primary, null);
        }
        return steps;
    }

    /// <summary>Whether a field character whose token position cannot be read (a token straddles it, or the
    /// zero-width tokens at its character offset do not pair with the paragraph's segments, as for a field nested
    /// in another field's result) is still emitted once, in place, by a span whose text is unchanged: that span
    /// covers the character's offset on both sides at the same distance from its start, holds every token at the
    /// offset, and is the first op to reach the offset on either side, so it takes both copies before any other op
    /// can.</summary>
    private static bool HeldInPlaceByUnchangedSpan(
        List<IrTokenOp> ops, IReadOnlyList<IrDiffToken> leftTokens, IReadOnlyList<IrDiffToken> rightTokens,
        int leftChar, int rightChar)
    {
        static bool TokensAtWithin(IReadOnlyList<IrDiffToken> tokens, int at, int start, int end)
        {
            for (int t = 0; t < tokens.Count; t++)
                if (tokens[t].StartChar <= at && at <= tokens[t].EndChar &&
                    (tokens[t].StartChar == tokens[t].EndChar || (tokens[t].StartChar < at && at < tokens[t].EndChar)) &&
                    (t < start || t >= end))
                    return false;
            return true;
        }
        for (int i = 0; i < ops.Count; i++)
        {
            var op = ops[i];
            if (op.LeftEnd > op.LeftStart && op.RightEnd > op.RightStart)
            {
                var (ls, le) = LeftSpanPositions(leftTokens, op);
                var (rs, re) = RightSpanPositions(rightTokens, op);
                if (ls <= leftChar && leftChar <= le && rs <= rightChar && rightChar <= re &&
                    leftChar - ls == rightChar - rs)
                    return KeepsTextUnchanged(op, leftTokens, rightTokens) &&
                           TokensAtWithin(leftTokens, leftChar, op.LeftStart, op.LeftEnd) &&
                           TokensAtWithin(rightTokens, rightChar, op.RightStart, op.RightEnd);
            }
            // An earlier op reaching the offset on one side would take that side's copy first.
            if ((op.LeftEnd > op.LeftStart && LeftSpanPositions(leftTokens, op) is var (l0, l1) && l0 <= leftChar && leftChar <= l1) ||
                (op.RightEnd > op.RightStart && RightSpanPositions(rightTokens, op) is var (r0, r1) && r0 <= rightChar && rightChar <= r1))
                return false;
        }
        return false;
    }

    /// <summary>Wrap a one-sided marker beside a placed field character as that side's revision. A marker inside a
    /// hyperlink (a table-of-contents entry's) comes in a clone of the hyperlink: the clone stays bare and each
    /// marker in it is wrapped, as a <c>w:del</c>/<c>w:ins</c> may hold a bookmark or comment endpoint there (the
    /// generic container wrap copies such children as they are). A hyperlink is the only container a field
    /// character is placed in (<see cref="SourceRunModel.SourceBoundaries"/>: a content control or smart tag is
    /// one atomic segment, and a nested container leaves the paragraph to the ops).</summary>
    private static IEnumerable<XElement> WrapOneSidedMarker(XElement runLevel, RevKind kind, RenderState state)
    {
        if (runLevel.Name != W.hyperlink)
            return WrapFieldAware(runLevel, kind, state);
        var container = new XElement(runLevel.Name, runLevel.Attributes());
        if (!IsDeleteGrade(kind))
            state.RegisterMediaReferences(container);
        foreach (var child in runLevel.Elements())
            container.Add(WrapOneSidedMarker(child, kind, state));
        return new[] { container };
    }

    private static bool IsOutside(IReadOnlyList<IrDiffToken> tokens, SourceRunModel.SourceBoundary boundary) =>
        tokens.Count > 0 && (boundary.Position < tokens[0].StartChar || boundary.Position > tokens[^1].EndChar);

    /// <summary>The token boundary at a source position, or -1 if a token straddles it or it is outside the tokens, which
    /// can be a slice of a paragraph that was split or merged.</summary>
    private static int SourceBoundaryTokenIndex(IReadOnlyList<IrDiffToken> tokens, SourceRunModel.SourceBoundary boundary)
    {
        if (IsOutside(tokens, boundary)) return -1;
        int before = 0;
        foreach (var token in tokens)
            if (token.EndChar <= boundary.Position) before++;
            else if (token.StartChar < boundary.Position) return -1;
        return before;
    }

    /// <summary>
    /// Merge consecutive <c>w:hyperlink</c> siblings that are PIECES OF ONE SOURCE LINK back into a single
    /// <c>w:hyperlink</c>. The token-op walk slices a hyperlink whose anchor is edited INTERNALLY into one wrapper
    /// per overlapping op (e.g. Equal "our " then del "website" then ins "homepage"); without re-joining them the
    /// rendered structure would be N adjacent links instead of the source's one, so accept/reject would match
    /// only at the text level, not the block ContentHash level.
    ///
    /// Adjacency is grouped by SOURCE-LINK IDENTITY (the transient <see cref="SourceLinkId"/> ordinal stamped in
    /// <see cref="SourceRunModel.Slice"/>), NOT by attribute equality. Two genuinely DISTINCT adjacent source
    /// links that happen to share a target carry DIFFERENT ordinals, so they never group — fixing the regression
    /// where attribute-equality grouping folded an unedited link plus the next link's edit into one link, so
    /// reject collapsed two source links into one (ContentHash divergence). All fragments of ONE edited link
    /// share the ordinal (the LEFT and RIGHT models number their Nth hyperlink identically), so an intra-anchor
    /// edit's Equal/del/ins pieces group together.
    ///
    /// The merge is still GATED to never join two links that may be DIFFERENT targets at the SAME ordinal. A
    /// wrapper is "revision-pure" when all its run-level children are <c>w:del</c>/<c>w:ins</c> (no plain
    /// <c>w:r</c>). The whole-anchor retarget case (WC019: a link's text AND href both change → pure
    /// <c>w:del</c>-link of the OLD target followed by a pure <c>w:ins</c>-link of the NEW target, the new id
    /// remapped post-assembly) is ordinal-0 del + ordinal-0 ins with NO plain piece — those MUST stay separate
    /// so the remap + empty-shell-drop restore the right/left link on each side. An intra-anchor TEXT edit always
    /// carries an Equal (plain-run) piece that anchors the group, so its del/ins pieces fold into a link that
    /// already holds a plain run — the gate lets that through. The transient ordinal marker is stripped from
    /// every wrapper before return so it never reaches output.
    /// </summary>
    private static List<XElement> CoalesceAdjacentHyperlinks(List<XElement> content)
    {
        var merged = new List<XElement>();
        int i = 0;
        while (i < content.Count)
        {
            var el = content[i];
            if (el.Name != W.hyperlink)
            {
                merged.Add(el);
                i++;
                continue;
            }

            // Gather the maximal run of adjacent hyperlinks that came from the SAME source link (same
            // SourceLinkId ordinal). They are pieces of the same token-op walk over one source-link char span;
            // the slicer emits one wrapper per overlapping op. Distinct adjacent links carry distinct ordinals and
            // so end the run, even when their attributes (target) coincide.
            int j = i + 1;
            while (j < content.Count && content[j].Name == W.hyperlink && SameSourceLink(el, content[j]))
                j++;

            int runLen = j - i;
            // Coalesce the run into ONE w:hyperlink when EITHER signal says the link's target is the SAME on both
            // sides:
            //   (1) it carries at least one plain (Equal/unchanged) run — some anchor text matched on both sides,
            //       so the link is the same link with an intra-anchor edit; OR
            //   (2) every fragment resolves to the SAME hyperlink TARGET (#232) — a single link whose ENTIRE
            //       anchor was replaced (pure del+ins, no shared token) still has one, unchanged target, so it
            //       must render as ONE w:hyperlink to be byte-faithful to the source's link structure.
            // A run with NO plain piece AND DIFFERING targets is a pure del→ins RETARGET (WC019: text AND href both
            // change → del-link of the OLD target, ins-link of the NEW target, the new id remapped post-assembly) —
            // those MUST stay separate so the remap + empty-shell-drop restore the right/left link on each side.
            // The target gate (not r:id-string equality) is essential: at coalesce time WC019's del/ins fragments
            // carry the SAME r:id STRING (the collision the remap later resolves), so only the RESOLVED target tells
            // a same-target text-rewrite apart from a genuine retarget.
            bool anyPlainRun = false;
            for (int k = i; k < j; k++)
                if (!IsRevisionPureHyperlink(content[k]))
                {
                    anyPlainRun = true;
                    break;
                }

            if (runLen > 1 && (anyPlainRun || AllFragmentsShareResolvedTarget(content, i, j)))
            {
                var combined = new XElement(el);                 // clone the first (carries the shell attributes)
                for (int k = i + 1; k < j; k++)
                    combined.Add(content[k].Elements());
                merged.Add(combined);
            }
            else
            {
                for (int k = i; k < j; k++)
                    merged.Add(content[k]);
            }
            i = j;
        }

        // Strip the transient source-link markers (ordinal + resolved target) from every emitted wrapper so they
        // never reach output. (The body-wide pt: sweep in Render would also catch them, but stripping here keeps
        // the markers an internal detail of the coalescer and protects callers that inspect the returned content
        // before that sweep.)
        foreach (var el in merged)
            if (el.Name == W.hyperlink)
            {
                el.Attribute(SourceLinkId)?.Remove();
                el.Attribute(SourceLinkTarget)?.Remove();
            }
        return merged;
    }

    /// <summary>True iff every wrapper in the half-open run <c>[start,end)</c> carries the SAME non-empty resolved
    /// hyperlink target (<see cref="SourceLinkTarget"/>). This is the #232 signal that a single source link whose
    /// entire anchor was replaced (pure <c>w:del</c>+<c>w:ins</c>, no shared token) is nonetheless ONE link with an
    /// unchanged target, so its fragments may be rejoined. A missing/empty target on any fragment (dangling or
    /// unresolvable id) fails conservatively — the run is not merged on the target basis. Because a del fragment
    /// carries the LEFT target and an ins/plain fragment the RIGHT target, agreement across the run means the
    /// target is identical on both sides — precisely what distinguishes a same-target text rewrite from a WC019
    /// retarget (whose del/ins targets differ).</summary>
    private static bool AllFragmentsShareResolvedTarget(List<XElement> content, int start, int end)
    {
        var target = content[start].Attribute(SourceLinkTarget)?.Value;
        if (string.IsNullOrEmpty(target))
            return false;
        for (int k = start + 1; k < end; k++)
            if (content[k].Attribute(SourceLinkTarget)?.Value != target)
                return false;
        return true;
    }

    /// <summary>True iff two emitted <c>w:hyperlink</c> wrappers came from the SAME source link — i.e. they carry
    /// the same transient <see cref="SourceLinkId"/> ordinal. A wrapper with no ordinal (defensive: a hyperlink
    /// that bypassed the ordinal-stamping slice path) matches only another with no ordinal AND the same target
    /// shell, so it never spuriously groups with a distinct link.</summary>
    private static bool SameSourceLink(XElement a, XElement b)
    {
        var ao = a.Attribute(SourceLinkId)?.Value;
        var bo = b.Attribute(SourceLinkId)?.Value;
        if (ao != null || bo != null)
            return ao == bo;
        return SameHyperlinkShell(a, b);
    }

    /// <summary>True iff a <c>w:hyperlink</c> carries no plain (Equal/unchanged) run — every run-level child is a
    /// revision wrapper (<c>w:del</c>/<c>w:ins</c>), or it is empty. (An empty link has no anchoring plain content
    /// either, so it counts as revision-pure for the coalescing gate.)</summary>
    private static bool IsRevisionPureHyperlink(XElement hyperlink) =>
        hyperlink.Elements().All(c => c.Name == W.del || c.Name == W.ins);

    /// <summary>True iff two <c>w:hyperlink</c> elements carry the same MEANINGFUL attribute set (name+value),
    /// i.e. they target the same link — so their run content can be merged. Ignores namespace declarations and
    /// Docxodus-internal <c>pt:</c> tracking attributes (notably the per-element <c>pt:Unid</c>, which is unique
    /// per source node and stripped before output), since those don't affect link identity.</summary>
    private static bool SameHyperlinkShell(XElement a, XElement b)
    {
        static List<XAttribute> Meaningful(XElement e) =>
            e.Attributes()
             .Where(at => !at.IsNamespaceDeclaration && at.Name.Namespace != PtOpenXml.pt && at.Name != PtOpenXml.Unid)
             .ToList();

        var aa = Meaningful(a);
        var bb = Meaningful(b);
        if (aa.Count != bb.Count)
            return false;
        foreach (var attr in aa)
        {
            var other = b.Attribute(attr.Name);
            if (other == null || other.Value != attr.Value)
                return false;
        }
        return true;
    }

    /// <summary>
    /// A <c>w:fldSimple</c> is NOT a valid child of <c>w:ins</c>/<c>w:del</c>, so wrapping a field-bearing
    /// run-level element directly is schema-invalid and keeping the <c>w:fldSimple</c> wrapper bare leaves a
    /// DANGLING empty field on accept/reject (e.g. an orphaned <c>REF</c> after the referencing paragraph is
    /// deleted — the field code survives with no content). Expand it to the equivalent <c>fldChar</c> run
    /// sequence (begin / instrText / separate / cached result / end) so the WHOLE field — code and result —
    /// rides in revision-wrappable runs and toggles cleanly: accept of a deletion drops the entire field,
    /// reject restores it live. The simple field's <c>w:dirty</c>/<c>w:fldLock</c> state and <c>w:fldData</c>
    /// move to the generated begin <c>w:fldChar</c>, preserving field semantics even though a direct simple-field
    /// serialization itself cannot live inside a revision. Any non-field run-level element is yielded unchanged.
    /// </summary>
    private static IEnumerable<XElement> ExpandFieldForRevision(XElement runLevel)
    {
        if (runLevel.Name != W.fldSimple)
        {
            yield return runLevel;
            yield break;
        }
        var instr = (string?)runLevel.Attribute(W.instr) ?? "";
        var begin = new XElement(W.fldChar, new XAttribute(W.fldCharType, "begin"));
        foreach (var attribute in runLevel.Attributes().Where(attribute =>
                     attribute.Name == W.dirty || attribute.Name == W.fldLock))
            begin.Add(new XAttribute(attribute));
        foreach (var fieldData in runLevel.Elements(W.fldData))
            begin.Add(new XElement(fieldData));
        yield return new XElement(W.r, begin);
        yield return new XElement(W.r,
            new XElement(W.instrText, new XAttribute(XNamespace.Xml + "space", "preserve"), instr));
        yield return new XElement(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, "separate")));
        foreach (var child in runLevel.Elements().Where(child => child.Name != W.fldData))
            // A simple field may legally contain another simple field. Flatten nested fields to their equivalent
            // fldChar run sequence before revisions are applied; otherwise the inner fldSimple would become an
            // invalid direct child of w:ins/w:del.
            foreach (var expanded in ExpandFieldForRevision(child))
                yield return expanded;
        yield return new XElement(W.r, new XElement(W.fldChar, new XAttribute(W.fldCharType, "end")));
    }

    /// <summary>Wrap a run-level element in a revision (<see cref="WrapRunLevel"/>), first expanding a
    /// <c>w:fldSimple</c> via <see cref="ExpandFieldForRevision"/> so a field is fully deletable/insertable.
    /// Inline custom XML and content controls use the existing cross-boundary envelope marks so their shells resolve
    /// with their runs. A control that shows nothing is marked only when its whole paragraph goes (<paramref name="wholeParagraph"/>).
    /// Yields one or more wrapped run-level elements.</summary>
    private static IEnumerable<XElement> WrapFieldAware(XElement runLevel, RevKind kind, RenderState state, bool wholeParagraph = false)
    {
        foreach (var part in ExpandFieldForRevision(runLevel))
        {
            if (NeedsEnvelopeMarks(part) || wholeParagraph && part.Name == W.sdt && part.Element(W.sdtContent) is not null)
            {
                var wrapper = new XElement(part);
                if (!IsDeleteGrade(kind))
                    state.RegisterMediaReferences(wrapper);
                var boundaries = MarkWholeSdtEnvelope(wrapper, kind, state);
                yield return boundaries.Before;
                yield return wrapper;
                yield return boundaries.After;
            }
            else
                yield return WrapRunLevel(part, kind, state);
        }
    }

    /// <summary>Whether an inserted or deleted inline wrapper must itself be marked, so that it goes with its runs. A content
    /// control that holds no diff token is not: an edit beside one that both documents have brings it along, and marked, it
    /// would be lost from one view.</summary>
    private static bool NeedsEnvelopeMarks(XElement inline) => inline.Name == W.customXml ||
        inline.Name == W.sdt && inline.Elements(W.sdtContent).Descendants().Any(e => IsEquation(e) ||
            e.Parent!.Name == W.r && !TokenlessRunChildren.Contains(e.Name) && !(e.Name == W.t && e.Value.Length == 0) &&
            !IrReader.IsShapetypeOnlyPicture(e));

    private static bool IsEquation(XElement e) => e.Name == M.oMath || e.Name == M.oMathPara;

    /// <summary>What a run can hold that gives no diff token.</summary>
    private static readonly HashSet<XName> TokenlessRunChildren = new()
        { W.rPr, W.lastRenderedPageBreak, W.commentReference, W.fldChar, W.instrText, W.delInstrText };

    // ----------------------------------------------------------------- rPrChange (format change)

    /// <summary>The <c>w:r</c> elements that should receive a <c>w:rPrChange</c> stamp for a FormatChanged span,
    /// given an emitted run-level element: the element itself when it IS a run, otherwise its descendant runs (a
    /// <c>w:hyperlink</c> wrapper holds its run(s) one level down). Non-run, run-less elements (bookmarks,
    /// zero-width markers) yield nothing — stamping an rPr onto them is schema-invalid.</summary>
    private static System.Collections.Generic.IEnumerable<XElement> RunsForFormatStamp(XElement runLevel) =>
        runLevel.Name == W.r
            ? new[] { runLevel }
            : runLevel.Descendants(W.r);

    /// <summary>
    /// The RIGHT runs of a text-equal, FORMAT-differing span (accepted-state formatting), each stamped with a
    /// <c>w:rPrChange</c> carrying the LEFT (old) rPr. Accept drops the rPrChange (keeps the right format); reject
    /// swaps the run's rPr to the rPrChange's inner rPr (restores the left format). The old rPr is rebuilt from the
    /// LEFT run's rPr at the aligned position, preserving modeled AND unmodeled left rPr. The span's raw text is
    /// equal on both sides, so left char lc aligns to right char rs + (lc - ls).
    /// <para>The LEFT span may cross SOURCE-RUN boundaries whose formatting DIFFERS (e.g. a bold run then an italic
    /// run) while the RIGHT is a single run. Stamping ONE rPrChange over the whole span would restore only the FIRST
    /// left format on reject, silently losing the rest. So the right span is split at the LEFT-format boundaries,
    /// each sub-span sliced by <paramref name="slice"/> and stamped with its one uniform old rPr. An empty boundary
    /// set (single left run, or several runs with identical rPr) yields exactly one slice of the whole span.</para>
    /// </summary>
    private static List<XElement> FormatChangedRuns(
        SourceRunModel leftRuns, int ls, int le, int rs, int re, Func<int, int, List<XElement>> slice,
        RenderState state)
    {
        var runs = new List<XElement>();
        var boundaries = leftRuns.FormatBoundaries(ls, le);
        int subStart = rs;
        for (int bi = 0; bi <= boundaries.Count; bi++)
        {
            int subEnd = bi < boundaries.Count ? rs + (boundaries[bi] - ls) : re;
            // Left format is uniform across the sub-span, so one RPrAtPosition at its start suffices.
            var oldRPr = leftRuns.RPrAtPosition(ls + (subStart - rs));
            foreach (var r in slice(subStart, subEnd))
            {
                // Only a w:r carries run formatting — bookmarks/zero-width markers pass through untouched
                // (stamping an rPr onto them is schema-invalid). A w:hyperlink wrapper holds its w:r(s) one level
                // down; stamp each contained run.
                foreach (var innerRun in RunsForFormatStamp(r))
                    ApplyRPrChange(innerRun, oldRPr, state);
                runs.Add(r);
            }
            subStart = subEnd;
        }
        return runs;
    }

    /// <summary>
    /// <paramref name="run"/> (the copy of the revised run <paramref name="source"/>), whose content the original holds
    /// in more than one format, as one run per original format: each holds the revised run's attributes and own
    /// properties, its part of the content in order, and a <c>w:rPrChange</c> with that part's original properties
    /// where they differ (issue #1784). Text is cut at the offsets where the original formatting changes; any other
    /// child goes with the format it aligned to, and a <c>w:lastRenderedPageBreak</c> rides with its neighbour. Null
    /// when the content cannot be placed exactly or the original formats it one way, so the caller marks it whole.
    /// </summary>
    private static List<XElement>? SplitAtOriginalFormats(XElement source, XElement run, IReadOnlyList<AlignedPiece> original, RenderState state)
    {
        var sourceChildren = source.Elements().Where(e => e.Name != W.rPr).ToList();
        var children = run.Elements().Where(e => e.Name != W.rPr).ToList();
        if (children.Count == 0 || children.Count != sourceChildren.Count)
            return null;

        var units = new List<(XElement Content, XElement? RPr, bool Rides)>();
        for (int i = 0; i < children.Count; i++)
        {
            var parts = original.Where(piece => ReferenceEquals(piece.Child, sourceChildren[i])).ToList();
            var child = children[i];
            if (child.Name == W.t)
            {
                var text = child.Value;
                if (parts.Count == 0)
                {
                    if (text.Length > 0) return null;
                    continue;
                }
                int start = parts[0].TextStart;
                if (parts[^1].TextEnd - start != text.Length || parts.Zip(parts.Skip(1)).Any(pair => pair.First.TextEnd != pair.Second.TextStart))
                    return null;
                foreach (var part in parts)
                {
                    var slice = text.Substring(part.TextStart - start, part.TextEnd - part.TextStart);
                    var t = new XElement(W.t, slice);
                    if (child.Attribute(XNamespace.Xml + "space") is { } space)
                        t.Add(new XAttribute(space));
                    else if (SourceRunModel.PreserveSpace(slice))
                        t.Add(new XAttribute(XNamespace.Xml + "space", "preserve"));
                    units.Add((t, part.RPr, false));
                }
            }
            else
            {
                if (parts.Count != 1) return null;
                units.Add((child, parts[0].RPr, child.Name == W.lastRenderedPageBreak));
            }
        }
        // A rendered page break has no formatting of its own to restore: it goes with the content after it, or before.
        for (int i = 0; i < units.Count; i++)
        {
            if (!units[i].Rides) continue;
            var neighbour = units.Skip(i + 1).Concat(units.Take(i).Reverse()).FirstOrDefault(unit => !unit.Rides);
            if (neighbour.Content is not null)
                units[i] = units[i] with { RPr = neighbour.RPr };
        }

        var groups = new List<(XElement? RPr, List<XElement> Content)>();
        foreach (var unit in units)
        {
            if (groups.Count > 0 && SourceRunModel.SameStampedRPr(groups[^1].RPr, unit.RPr))
                groups[^1].Content.Add(unit.Content);
            else
                groups.Add((unit.RPr, new List<XElement> { unit.Content }));
        }
        if (groups.Count < 2)
            return null;

        var own = run.Element(W.rPr);
        var pieces = new List<XElement>();
        foreach (var (rPr, content) in groups)
        {
            var piece = new XElement(W.r, run.Attributes(), own is null ? null : new XElement(own),
                content.Select(element => new XElement(element)));
            if (!SourceRunModel.SameStampedRPr(rPr, own))
                ApplyRPrChange(piece, rPr, state);
            pieces.Add(piece);
        }
        return pieces;
    }

    /// <summary>
    /// Stamp <paramref name="run"/> (a RIGHT-side run rebuilt over a FormatChanged span) with a
    /// <c>w:rPrChange</c> carrying <paramref name="oldRPr"/> (the LEFT/old run properties). The rPrChange is
    /// the LAST child of the run's <c>w:rPr</c> (schema order). Accept drops it (run keeps its right rPr);
    /// reject swaps the run's rPr to the rPrChange's inner rPr (restoring the left formatting). When the run
    /// has no <c>w:rPr</c> yet, an empty one is created so the right-side (accepted) format is "no rPr".
    /// </summary>
    private static void ApplyRPrChange(XElement run, XElement? oldRPr, RenderState state)
    {
        var rPr = run.Element(W.rPr);
        if (rPr == null)
        {
            rPr = new XElement(W.rPr);
            run.AddFirst(rPr);
        }
        // Idempotence: never stack rPrChange markers.
        rPr.Elements(W.rPrChange).Remove();
        // The inner rPr is the OLD properties; an absent/empty old rPr is encoded as an empty w:rPr.
        var inner = oldRPr != null ? StripUnids(new XElement(W.rPr, oldRPr.Attributes(), oldRPr.Elements())) : new XElement(W.rPr);
        rPr.Add(new XElement(W.rPrChange, state.RevisionAttributes(), inner));
    }

    /// <summary>Record the paragraph mark's original run properties (<paramref name="leftPPr"/>'s <c>w:rPr</c>) as
    /// a <c>w:pPr/w:rPr/w:rPrChange</c> on <paramref name="pPr"/>, creating the mark <c>w:rPr</c> in its schema slot.
    /// The mark is outside <c>w:pPrChange</c> by schema; Word tracks it this way.</summary>
    private static void StampMarkRPrChange(XElement pPr, XElement? leftPPr, RenderState state)
    {
        var markRPr = pPr.Element(W.rPr);
        if (markRPr == null)
        {
            markRPr = new XElement(W.rPr);
            // Schema position: the mark rPr follows every pPr property child, before sectPr/pPrChange.
            var before = pPr.Elements().FirstOrDefault(e => e.Name == W.sectPr || e.Name == W.pPrChange);
            if (before != null) before.AddBeforeSelf(markRPr);
            else pPr.Add(markRPr);
        }
        markRPr.Elements(W.rPrChange).Remove();
        var leftMark = leftPPr?.Element(W.rPr);
        var markInner = leftMark != null
            ? StripUnids(new XElement(W.rPr, leftMark.Attributes(), leftMark.Elements().Where(IsMarkFormat)))
            : new XElement(W.rPr);
        markRPr.Add(new XElement(W.rPrChange, state.RevisionAttributes(), markInner));
    }

    /// <summary>
    /// Stamp native PARAGRAPH-property revision markup (block-format-change family, 2026-07-03) on an
    /// emitted right-sourced paragraph: a <c>w:pPrChange</c> as the LAST child of the paragraph's pPr when
    /// the pPr differs under the format-comparison policy (inner = the LEFT pPr minus <c>w:rPr</c>/
    /// <c>w:sectPr</c>/<c>w:pPrChange</c> — the CT_PPrBase constraint: the mark rPr and section props are
    /// outside pPrChange scope by schema), and a <c>w:pPr/w:rPr/w:rPrChange</c> when the paragraph-MARK
    /// rPr differs canonically (inner = the LEFT mark rPr). Accept keeps the right properties (markers
    /// drop); reject restores the left (RevisionProcessor swaps the inner back, carrying the current mark
    /// rPr and inline sectPr). No-op when <see cref="IrDiffSettings.TrackBlockFormatChanges"/> is off —
    /// the Consolidate-pipeline pin.
    /// </summary>
    private static void ApplyBlockFormatChanges(XElement newPara, XElement leftPara, XElement rightPara, RenderState state)
    {
        // Two independent slices: the inline sectPr gated on the section flag, then pPr (+ mark rPr) gated on
        // the PARAGRAPH flag (so the composite can stamp pPrChange but not sectPrChange — B1 vs B2). A
        // one-sided inline sectPr (added/removed) is handled by the structural whole-paragraph replacement.
        ReconcileSectionBreaks(newPara, leftPara, state);
        if (!state.Settings.TrackParagraphFormatChanges)
            return;

        var leftPPr = leftPara.Element(W.pPr);
        var rightPPr = rightPara.Element(W.pPr);
        if (state.ChangedDefaultParagraphStyleId is not null)
        {
            // An implicit RIGHT default must become an explicit reference under the retained LEFT
            // default. Archive the original LEFT pPr, so Reject restores its own default selection.
            if (rightPPr?.Element(W.pStyle) is null)
            {
                BindChangedDefaultParagraphStyle(newPara, state);
                rightPPr = new XElement(rightPPr ?? new XElement(W.pPr));
                rightPPr.AddFirst(new XElement(W.pStyle, new XAttribute(W.val, state.ChangedDefaultParagraphStyleId)));
            }
        }

        // Policy-gated pPr delta: ModeledOnly compares the modeled ParaKey (the delta a consumer-grade
        // report can describe; unmodeled-only deltas stay untracked — the documented rPr-parallel blind
        // spot); Full compares canonically (unid/rsid-stripped, rPr/sectPr/pPrChange excluded).
        bool pPrDiffers = PPrChangeDiffers(leftPPr, rightPPr, state);

        // The paragraph-MARK rPr is outside pPrChange by schema; Word tracks it as w:pPr/w:rPr/w:rPrChange.
        // Compared canonically under both policies (the mark has no token to carry a run-level rPrChange).
        bool markDiffers = !IrHasher.CanonicalHash(MarkRPrForCompare(leftPPr))
            .Equals(IrHasher.CanonicalHash(MarkRPrForCompare(rightPPr)));

        if (!pPrDiffers && !markDiffers)
            return;

        var pPr = newPara.Element(W.pPr);
        if (pPr == null)
        {
            pPr = new XElement(W.pPr);
            newPara.AddFirst(pPr);
        }

        if (markDiffers)
            StampMarkRPrChange(pPr, leftPPr, state);

        if (pPrDiffers)
        {
            var inner = leftPPr != null
                ? StripUnids(new XElement(W.pPr, leftPPr.Attributes(),
                      leftPPr.Elements().Where(e => e.Name != W.rPr && e.Name != W.sectPr && e.Name != W.pPrChange)))
                : new XElement(W.pPr);
            pPr.Elements(W.pPrChange).Remove();
            pPr.Add(new XElement(W.pPrChange, state.RevisionAttributes(), inner));   // last child of pPr
        }
    }

    /// <summary>
    /// The shared pPr-differs test of every surviving-pilcrow path (paired paragraph, cross-paragraph
    /// Equal cell, split/merge survivor, replace-gap shared pilcrow): policy-gated — ModeledOnly compares
    /// the modeled <see cref="IrModeledFormat.ParaKey"/>, Full compares canonically. Both sides are first
    /// normalized by the SAME rule the emitted output obeys (decoded 2026-07-27 from reference compare
    /// output): a <c>w:pStyle</c> neither document defines is ignored — the renderer drops it from
    /// the emitted pPr via <see cref="DropUnresolvableStyleRef"/>, and counting it in the comparison
    /// stamped a pPrChange whose old and new payloads were property-identical (the reference emits none).
    /// The jc=left explicit-default fold lives inside <see cref="IrModeledFormat.ParaKey"/> itself.
    /// </summary>
    private static bool PPrChangeDiffers(XElement? leftPPr, XElement? rightPPr, RenderState state)
    {
        if (state.Settings.FormatComparison == IrFormatComparison.ModeledOnly)
            return IrModeledFormat.ParaKey(IrReader.MapParaFormat(DropUnresolvableForCompare(leftPPr, state))) !=
                   IrModeledFormat.ParaKey(IrReader.MapParaFormat(DropUnresolvableForCompare(rightPPr, state)));
        return !IrHasher.CanonicalHash(PPrForCompare(leftPPr)).Equals(IrHasher.CanonicalHash(PPrForCompare(rightPPr)));
    }

    /// <summary>A pPr clone with an unresolvable <c>w:pStyle</c> removed, for comparison purposes only
    /// (the original is never mutated); pass-through when the style resolves or no registry exists.</summary>
    private static XElement? DropUnresolvableForCompare(XElement? pPr, RenderState state)
    {
        if (pPr is null)
            return pPr;
        if (pPr.Element(W.pStyle) is not { } pStyle || (string?)pStyle.Attribute(W.val) is not { } id ||
            state.PairedParagraphStyleResolves(id))
            return pPr;
        var clone = new XElement(pPr);
        clone.Elements(W.pStyle).Remove();
        return clone;
    }

    /// <summary>The pPrChange-comparable projection of a pPr: its property children only (no mark rPr, no
    /// inline sectPr, no pPrChange marker); a null pPr compares as an EMPTY pPr (no direct properties).</summary>
    private static XElement PPrForCompare(XElement? pPr) =>
        pPr == null
            ? new XElement(W.pPr)
            : new XElement(W.pPr, pPr.Attributes(),
                  pPr.Elements().Where(e => e.Name != W.rPr && e.Name != W.sectPr && e.Name != W.pPrChange));

    /// <summary>The paragraph-mark rPr of a pPr, minus any rPrChange marker; null/absent compares as empty.</summary>
    private static XElement MarkRPrForCompare(XElement? pPr)
    {
        var rPr = pPr?.Element(W.rPr);
        return rPr == null
            ? new XElement(W.rPr)
            : new XElement(W.rPr, rPr.Attributes(), rPr.Elements().Where(IsMarkFormat));
    }

    /// <summary>A paragraph mark's formatting, as opposed to the revision markers a redline puts on the mark (its
    /// inserted, deleted or moved flags and its own property change).</summary>
    private static bool IsMarkFormat(XElement e) =>
        e.Name != W.rPrChange && e.Name != W.ins && e.Name != W.del && e.Name != W.moveFrom && e.Name != W.moveTo;

    // ----------------------------------------------- table-shell property revisions (block-format family)

    // Per-shell inner-exclusion sets (the CT_*Base vs CT_* delta): a *PrChange's inner carries the shell's
    // FORMAT children only — never its own change marker or the revision markers a redline layers on top.
    private static readonly XName[] TblPrInnerExclude = { W.tblPrChange };
    private static readonly XName[] TblGridInnerExclude = { W.tblGridChange };
    private static readonly XName[] TrPrInnerExclude = { W.ins, W.del, W.trPrChange };
    private static readonly XName[] TcPrInnerExclude = { W.cellIns, W.cellDel, W.cellMerge, W.tcPrChange };
    private static readonly XName[] TblPrExInnerExclude = { W.tblPrExChange };

    /// <summary>
    /// Stamp the two TABLE-LEVEL native shell markers where the emitted right shell differs from the left:
    /// <c>w:tblPrChange</c> and <c>w:tblGridChange</c>. Row/cell shells are handled per-row by
    /// <see cref="ApplyRowAndCellShellChanges"/> (the Modified-table path interleaves inserted/deleted rows,
    /// so only the caller — which pairs rows by anchor — knows the correct left row). No-op when block-format
    /// tracking is off.
    /// </summary>
    private static void ApplyTableLevelShellChanges(XElement newTbl, XElement leftTbl, RenderState state)
    {
        if (!state.Settings.TrackTableFormatChanges)
            return;

        ApplyShellChange(newTbl, W.tblPr, W.tblPrChange, leftTbl.Element(W.tblPr), state, idOnly: false, TblPrInnerExclude);
        ApplyShellChange(newTbl, W.tblGrid, W.tblGridChange, leftTbl.Element(W.tblGrid), state, idOnly: true, TblGridInnerExclude);
    }

    /// <summary>Stamp a row's <c>w:trPrChange</c> and each of its cells' <c>w:tcPrChange</c> (cells paired
    /// positionally against the left row) where the emitted right shells differ from the left.  This helper
    /// remains for content-equal/legacy positional rows; ordinary-grid ModifyRow rendering calls the row and
    /// cell halves separately so an interior cellIns cannot shift tcPr history pairing.</summary>
    private static void ApplyRowAndCellShellChanges(XElement newRow, XElement leftRow, RenderState state)
    {
        ApplyRowShellChanges(newRow, leftRow, state);
        if (!state.Settings.TrackTableFormatChanges)
            return;

        var leftCells = RowCells(leftRow);
        var newCells = RowCells(newRow);
        for (int c = 0; c < newCells.Count && c < leftCells.Count; c++)
            ApplyPairedCellShellChange(newCells[c], leftCells[c], state);
    }

    /// <summary>Apply only the paired row-level shell histories.</summary>
    private static void ApplyRowShellChanges(XElement newRow, XElement leftRow, RenderState state)
    {
        if (!state.Settings.TrackTableFormatChanges)
            return;

        ApplyShellChange(newRow, W.trPr, W.trPrChange, leftRow.Element(W.trPr), state, idOnly: false, TrPrInnerExclude);
        ApplyShellChange(newRow, W.tblPrEx, W.tblPrExChange, leftRow.Element(W.tblPrEx), state, idOnly: false, TblPrExInnerExclude);
    }

    /// <summary>
    /// Apply a tcPr history for one explicitly paired cell.  A right-only cell insertion deliberately never
    /// calls this: its <c>w:cellIns</c> is its complete revision history, and borrowing a shifted left tcPr
    /// would corrupt rejection.
    /// </summary>
    private static void ApplyPairedCellShellChange(XElement newCell, XElement leftCell, RenderState state)
    {
        if (!state.Settings.TrackTableFormatChanges)
            return;
        ApplyShellChange(newCell, W.tcPr, W.tcPrChange, leftCell.Element(W.tcPr), state,
            idOnly: false, TcPrInnerExclude);
    }

    /// <summary>Apply ONE composed block-format shell across reviewers (Consolidate B2): swap the winning
    /// reviewer's shell into <paramref name="host"/> (accept ≡ winner) and stamp the change marker with
    /// inner = BASE shell (reject ≡ base), attributed to the winner's author. No-op when
    /// <paramref name="shellRef"/> is null (base shell kept — already present in host from its base clone) or
    /// the table slice is off.</summary>
    private static void ApplyComposedShell(
        XElement host, XElement baseHost, IrComposedShellRef? shellRef,
        XName shellName, XName changeName, XName[] innerExclude, bool idOnly,
        IReadOnlyList<IrDocument> reviewerIrs, RenderState state,
        Func<IrDocument, string, XElement?> findWinnerHost)
    {
        if (!state.Settings.TrackTableFormatChanges || shellRef == null
            || shellRef.Reviewer < 0 || shellRef.Reviewer >= reviewerIrs.Count)
            return;
        var winnerHost = findWinnerHost(reviewerIrs[shellRef.Reviewer], shellRef.RightAnchor);
        if (winnerHost == null)
            return;

        // Swap in the winner's shell (accept ≡ winner): drop host's base-cloned shell, insert the winner's in
        // schema order; ApplyShellChange then captures the BASE shell into the marker inner (reject ≡ base).
        host.Elements(shellName).Remove();
        if (winnerHost.Element(shellName) is { } winnerShell)
            InsertShellInSchemaOrder(host, StripUnids(new XElement(winnerShell)), shellName);

        var saved = state.AuthorOverride;
        state.AuthorOverride = shellRef.Author;
        ApplyShellChange(host, shellName, changeName, baseHost.Element(shellName), state, idOnly, innerExclude);
        state.AuthorOverride = saved;
    }

    /// <summary>Apply the composed TABLE-level shells (tblPr/tblGrid) to a composed table's output element (B2).</summary>
    private static void ApplyComposedTableShell(
        XElement newTbl, XElement baseTbl, IrComposedTableShell? shell,
        IReadOnlyList<IrDocument> reviewerIrs, RenderState state)
    {
        if (shell == null)
            return;
        ApplyComposedShell(newTbl, baseTbl, shell.TblPr, W.tblPr, W.tblPrChange, TblPrInnerExclude, idOnly: false, reviewerIrs, state, FindTableSource);
        ApplyComposedShell(newTbl, baseTbl, shell.TblGrid, W.tblGrid, W.tblGridChange, TblGridInnerExclude, idOnly: true, reviewerIrs, state, FindTableSource);
    }

    /// <summary>Apply the composed ROW-level shells (trPr/tblPrEx) to a composed row's output element (B2).</summary>
    private static void ApplyComposedRowShell(
        XElement newRow, XElement baseRow, IrAuthoredRowOp rowOp,
        IReadOnlyList<IrDocument> reviewerIrs, RenderState state)
    {
        ApplyComposedShell(newRow, baseRow, rowOp.TrPr, W.trPr, W.trPrChange, TrPrInnerExclude, idOnly: false, reviewerIrs, state, FindRowSource);
        ApplyComposedShell(newRow, baseRow, rowOp.TblPrEx, W.tblPrEx, W.tblPrExChange, TblPrExInnerExclude, idOnly: false, reviewerIrs, state, FindRowSource);
    }

    /// <summary>The source <c>w:tbl</c> a table anchor resolves to in <paramref name="ir"/> (tables ARE in the
    /// AnchorIndex, unlike rows/cells).</summary>
    private static XElement? FindTableSource(IrDocument ir, string tableAnchor) =>
        ir.AnchorIndex.TryGetValue(tableAnchor, out var b) && b is IrTable t ? t.Source.Element : null;

    /// <summary>Stamp <c>w:sectPrChange</c> on the composed output's trailing <c>w:sectPr</c> for a composed
    /// section change (Consolidate B2): resolve the winning reviewer's trailing <c>w:sectPr</c> and apply its
    /// properties (accept ≡ winner) while capturing the base properties into the marker (reject ≡ base),
    /// attributed to the winner's author. Header/footer references are preserved (owned by the hdr/ftr
    /// machinery). No-op when the section slice is off or no winner was attributed.</summary>
    internal static void ApplyComposedTrailingSectPr(
        XElement trailingSectPr, IrComposedShellRef? sectRef,
        IReadOnlyList<IrDocument> reviewerIrs, RenderState state)
    {
        if (!state.Settings.TrackSectionFormatChanges || sectRef == null
            || sectRef.Reviewer < 0 || sectRef.Reviewer >= reviewerIrs.Count)
            return;
        var winnerSectPr = SourceElement(sectRef.RightAnchor, reviewerIrs[sectRef.Reviewer]);
        if (winnerSectPr == null || winnerSectPr.Name != W.sectPr || !SectPrPropsDiffer(trailingSectPr, winnerSectPr))
            return;

        var saved = state.AuthorOverride;
        state.AuthorOverride = sectRef.Author;
        ApplySectPrChange(trailingSectPr, trailingSectPr, winnerSectPr, state);
        state.AuthorOverride = saved;
    }

    /// <summary>
    /// Core table-shell stamper. <paramref name="host"/> already carries the RIGHT shell (from a verbatim
    /// clone) or none. When the left/right shells differ (canonical, excluding <paramref name="innerExclude"/>
    /// + the change marker), append <paramref name="changeName"/> as the LAST child of the (right) shell,
    /// creating an empty shell in schema position if the right had none. The change's inner is the LEFT shell's
    /// format children (unids stripped, exclusions dropped). <paramref name="idOnly"/> ⇒ CT_Markup attributes
    /// (a bare <c>w:id</c>, as <c>w:tblGridChange</c> requires); otherwise author/date/id.
    /// </summary>
    private static void ApplyShellChange(
        XElement host, XName shellName, XName changeName, XElement? leftShell, RenderState state,
        bool idOnly, XName[] innerExclude)
    {
        var rightShell = host.Element(shellName);
        if (!ShellDiffers(leftShell, rightShell, changeName, innerExclude))
            return;

        if (rightShell == null)
        {
            rightShell = new XElement(shellName);
            InsertShellInSchemaOrder(host, rightShell, shellName);
        }

        rightShell.Elements(changeName).Remove();   // idempotence

        var inner = leftShell != null
            ? StripUnids(new XElement(shellName, leftShell.Attributes(),
                  leftShell.Elements().Where(e => e.Name != changeName && !innerExclude.Contains(e.Name))))
            : new XElement(shellName);

        var change = idOnly
            ? new XElement(changeName, new XAttribute(W.id, state.NextId()), inner)
            : new XElement(changeName, state.RevisionAttributes(), inner);
        rightShell.Add(change);   // last child of the shell
    }

    /// <summary>True when two table shells differ ignoring their change markers, the listed revision markers,
    /// and canonical noise (unids/rsids). An absent shell compares equal to an empty/format-less shell.</summary>
    private static bool ShellDiffers(XElement? left, XElement? right, XName changeName, XName[] exclude)
        => !IrHasher.CanonicalHash(CleanShell(left, changeName, exclude))
            .Equals(IrHasher.CanonicalHash(CleanShell(right, changeName, exclude)));

    /// <summary>A shell projected to its comparable format content under a FIXED container name (so absent vs
    /// empty-shell compare equal): the shell's attributes + its non-excluded, non-change-marker children.</summary>
    private static XElement CleanShell(XElement? shell, XName changeName, XName[] exclude)
    {
        var c = new XElement("shell");
        if (shell != null)
        {
            c.Add(shell.Attributes());
            foreach (var e in shell.Elements().Where(e => e.Name != changeName && !exclude.Contains(e.Name)))
                c.Add(new XElement(e));
        }
        return c;
    }

    /// <summary>Insert a freshly-created shell element at its schema position: <c>w:tblPr</c> first in the
    /// table; <c>w:tblGrid</c> after <c>w:tblPr</c>; <c>w:trPr</c> after an existing <c>w:tblPrEx</c> (CT_Row
    /// orders <c>tblPrEx</c> before <c>trPr</c>), else first; <c>w:tcPr</c> first in the cell.</summary>
    private static void InsertShellInSchemaOrder(XElement host, XElement shell, XName shellName)
    {
        if (shellName == W.tblGrid)
        {
            var tblPr = host.Element(W.tblPr);
            if (tblPr != null) { tblPr.AddAfterSelf(shell); return; }
        }
        else if (shellName == W.trPr)
        {
            var tblPrEx = host.Element(W.tblPrEx);
            if (tblPrEx != null) { tblPrEx.AddAfterSelf(shell); return; }
        }
        host.AddFirst(shell);
    }

    // -------------------------------------------------- trailing section-property revision (Phase 3)

    /// <summary>A sectPr child that belongs to the tracked PROPERTY set: everything except the header/footer
    /// references (owned by the header/footer machinery) and the change marker itself (CT_SectPrBase).</summary>
    private static bool IsSectPrProp(XElement e)
        => !IsStoryReference(e) && e.Name != W.sectPrChange;

    private static bool IsStoryReference(XElement e)
        => e.Name == W.headerReference || e.Name == W.footerReference;

    /// <summary>
    /// The DEFAULT section standing in for a side that has no trailing sectPr, as Word materializes it
    /// when that side is the ACCEPTED state (right missing): full page setup, single column.
    /// </summary>
    private static XElement DefaultSectPrLive() => new(W.sectPr,
        new XElement(W.type, new XAttribute(W.val, "nextPage")),
        new XElement(W.pgSz, new XAttribute(W._w, "12240"), new XAttribute(W.h, "15840")),
        DefaultSectPrMargins(),
        new XElement(W.cols, new XAttribute(W.num, "1"), new XAttribute(W.space, "720")),
        new XElement(W.docGrid, new XAttribute(W.linePitch, "360")));

    /// <summary>
    /// The DEFAULT section standing in for a side that has no trailing sectPr, as Word materializes it
    /// inside a <c>w:sectPrChange</c> archive (left missing): margins and single column only.
    /// </summary>
    private static XElement DefaultSectPrArchive() => new(W.sectPr,
        DefaultSectPrMargins(),
        new XElement(W.cols, new XAttribute(W.num, "1")));

    /// <summary>
    /// A sectPr's tracked properties overlaid on the default section — the EFFECTIVE page setup used
    /// when one side's trailing sectPr is absent: an explicit property replaces its default slot, a
    /// property with no default slot (titlePg, pgNumType, …) rides along, an omitted one reads as
    /// its default.
    /// </summary>
    private static XElement EffectiveSectPrProps(XElement sectPr)
    {
        var effective = DefaultSectPrLive();
        foreach (var e in sectPr.Elements().Where(IsSectPrProp))
        {
            var clone = StripUnids(new XElement(e));
            var slot = effective.Elements(e.Name).FirstOrDefault();
            if (slot != null)
                slot.ReplaceWith(clone);
            else
                effective.Add(clone);
        }
        return effective;
    }

    private static XElement DefaultSectPrMargins() => new(W.pgMar,
        new XAttribute(W.top, "1440"), new XAttribute(W.right, "1440"),
        new XAttribute(W.bottom, "1440"), new XAttribute(W.left, "1440"),
        new XAttribute(W.header, "720"), new XAttribute(W.footer, "720"),
        new XAttribute(W.gutter, "0"));

    /// <summary>True when two trailing sectPrs differ in their tracked PROPERTIES (page setup/columns/…),
    /// ignoring header/footer references, the change marker, canonical noise (rsids) and values that only
    /// restate a default.</summary>
    private static bool SectPrPropsDiffer(XElement left, XElement right)
        => !IrHasher.CanonicalHash(SectPrPropsContainer(left)).Equals(IrHasher.CanonicalHash(SectPrPropsContainer(right)));

    private static XElement SectPrPropsContainer(XElement sectPr)
    {
        var c = new XElement("sect");
        foreach (var e in SectionPropertyDefaults.WithoutStatedDefaults(sectPr).Elements().Where(IsSectPrProp))
            c.Add(new XElement(e));
        return c;
    }

    /// <summary>
    /// Stamp native <c>w:sectPrChange</c> on the output (left-based) trailing sectPr: capture the LEFT
    /// properties into the change marker's inner (CT_SectPrBase — no references), replace the output's
    /// properties with the RIGHT (accepted-state) properties, and keep the output's references (owned by the
    /// header/footer machinery). Accept drops the marker (right properties remain); reject restores the left
    /// properties while preserving the references (via the <see cref="RevisionProcessor"/> sectPrChange fix).
    /// </summary>
    private static void ApplySectPrChange(XElement outputSectPr, XElement oldSectPr, XElement rightSectPr, RenderState state)
    {
        // Snapshot BOTH the OLD (change-inner) props and the RIGHT (accepted) props BEFORE mutating output —
        // `outputSectPr` may alias `oldSectPr` (the trailing case: output starts as the left clone) OR
        // `rightSectPr` (the mid-doc inline case: output starts as the right clone), so reading either after
        // the strip would be wrong.
        var inner = new XElement(W.sectPr);
        foreach (var e in oldSectPr.Elements().Where(IsSectPrProp))
            inner.Add(StripUnids(new XElement(e)));
        var current = new XElement(W.sectPr, rightSectPr.Elements().Where(IsSectPrProp)
            .Select(e => StripUnids(new XElement(e))));
        // Each side states what the other states, defaults included (issue #1775).
        SectionPropertyDefaults.StateOmitted(inner, current);
        SectionPropertyDefaults.StateOmitted(current, inner);

        outputSectPr.Elements().Where(IsSectPrProp).Remove();   // strip current props (references stay)
        outputSectPr.Add(current.Elements());                    // apply the right (accepted) props after refs
        outputSectPr.Add(new XElement(W.sectPrChange, state.RevisionAttributes(), inner));   // last child
    }

    // ----------------------------------------------------------------- helpers

    /// <summary>
    /// Recreate hyperlink/external relationships referenced by RIGHT-sourced clones into the LEFT main part.
    /// A <c>w:hyperlink/@r:id</c> (or any r:id resolving to a hyperlink/external relationship, never a part)
    /// must point at a relationship that exists in the output package, or accept/reject re-reads the target as
    /// null and the framed-target content hash diverges. We recreate each missing relationship with the SAME id
    /// when that id is free in the left part (the common case — ids rarely collide across the two documents).
    /// </summary>
    private static void ImportHyperlinkAndExternalRelationships(
        IReadOnlyList<XElement> rightClones, OpenXmlPart leftMain, OpenXmlPart rightMain)
    {
        var leftHyper = leftMain.HyperlinkRelationships.ToDictionary(r => r.Id, StringComparer.Ordinal);
        var leftExternalIds = new HashSet<string>(leftMain.ExternalRelationships.Select(r => r.Id), StringComparer.Ordinal);
        // ALL ids in use on the left part, any relationship kind. An id "free" among left hyperlinks
        // may still be TAKEN by a part relationship (comments.xml, an image, ...) — recreating the right
        // relationship under it makes System.IO.Packaging throw XmlException ("ID conflicts with the ID
        // of an existing relationship"), so those must take the remap path, not the same-id path.
        var leftUsedIds = UsedRelationshipIds(leftMain);
        var rightHyper = rightMain.HyperlinkRelationships.ToDictionary(r => r.Id, StringComparer.Ordinal);
        var rightExternal = rightMain.ExternalRelationships.ToDictionary(r => r.Id, StringComparer.Ordinal);

        // Collect referenced r:ids across all right clones.
        var referenced = new HashSet<string>(StringComparer.Ordinal);
        foreach (var clone in rightClones)
            foreach (var attr in clone.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == R.r))
            {
                var id = (string?)attr;
                if (!string.IsNullOrEmpty(id))
                    referenced.Add(id);
            }

        foreach (var id in referenced)
        {
            if (rightHyper.TryGetValue(id, out var hr))
            {
                if (!leftUsedIds.Contains(id))
                {
                    // The id is FREE in the left part — recreate the relationship under the SAME id so the
                    // cloned w:hyperlink/@r:id keeps resolving (the common, no-collision case).
                    try { leftMain.AddHyperlinkRelationship(hr.Uri, hr.IsExternal, id); }
                    catch (Exception ex) when (ex is ArgumentException or InvalidOperationException) { }
                }
                else if (!leftHyper.ContainsKey(id))
                {
                    // The id is taken by a left relationship of a DIFFERENT KIND (a part relationship —
                    // comments.xml, an image, ...): recreating under the same id is impossible, and the
                    // cloned r:id would resolve to the wrong object. Remap to a fresh id.
                    if (hr.Uri is { } takenUri)
                    {
                        string fresh = FreshRelationshipId(leftMain);
                        leftMain.AddHyperlinkRelationship(takenUri, hr.IsExternal, fresh);
                        RewriteReferenceId(rightClones, id, fresh);
                    }
                }
                else if (hr.Uri is { } hrUri &&
                         !string.Equals(leftHyper[id].Uri?.ToString(), hrUri.ToString(), StringComparison.Ordinal))
                {
                    // COLLISION (WC019): the id already names a DIFFERENT left hyperlink (Before → ericwhite.com,
                    // After → ericwhite2.com both as rId4). Reusing it would leave the cloned right hyperlink
                    // pointing at the LEFT target. True rId REMAP: mint a fresh id, recreate the right target
                    // under it, and rewrite the cloned @r:id so accept reads the RIGHT target. (Same id + same
                    // target is a no-op — the existing left relationship already resolves correctly.)
                    string fresh = FreshRelationshipId(leftMain);
                    leftMain.AddHyperlinkRelationship(hrUri, hr.IsExternal, fresh);
                    RewriteReferenceId(rightClones, id, fresh);
                }
            }
            else if (rightExternal.TryGetValue(id, out var er))
            {
                if (!leftUsedIds.Contains(id))
                {
                    try { leftMain.AddExternalRelationship(er.RelationshipType, er.Uri, id); }
                    catch (Exception ex) when (ex is ArgumentException or InvalidOperationException) { }
                }
                else if (!leftExternalIds.Contains(id))
                {
                    // Taken by a non-external left relationship (part/hyperlink/data) — remap, as above.
                    if (er.Uri is { } takenUri)
                    {
                        string fresh = FreshRelationshipId(leftMain);
                        leftMain.AddExternalRelationship(er.RelationshipType, takenUri, fresh);
                        RewriteReferenceId(rightClones, id, fresh);
                    }
                }
                else
                {
                    var leftEr = leftMain.ExternalRelationships.FirstOrDefault(r => r.Id == id);
                    if (er.Uri is { } erUri &&
                        (leftEr is null || !string.Equals(leftEr.Uri?.ToString(), erUri.ToString(), StringComparison.Ordinal)))
                    {
                        // Same collision class for an external (non-hyperlink) relationship: remap to a fresh id.
                        string fresh = FreshRelationshipId(leftMain);
                        leftMain.AddExternalRelationship(er.RelationshipType, erUri, fresh);
                        RewriteReferenceId(rightClones, id, fresh);
                    }
                }
            }
        }
    }

    /// <summary>One deliberately narrow style-normalization candidate. It is created only for a
    /// total main-body replacement whose LEFT stories cannot observe a newly-defaulted paragraph
    /// style after rejection. The style ids are the complete RIGHT paragraph-style closure actually
    /// reachable from inserted blocks, including default and basedOn ancestors.</summary>
    private sealed class InsertedStyleNormalization
    {
        public InsertedStyleNormalization(HashSet<string> usedStyleIds)
        {
            UsedStyleIds = usedStyleIds;
        }

        public HashSet<string> UsedStyleIds { get; }

        public bool Uses(string styleId) => UsedStyleIds.Contains(styleId);
    }

    /// <summary>
    /// Build the first reversible document-presentation plan. It intentionally admits only literal docDefaults
    /// changes in a simple story universe: package parts remain left-owned, and no theme/numbering/settings,
    /// glossary, pre-existing style history, or complex consumer can be mistaken for a style-revision problem.
    /// Unsupported presentation changes stay visible as the left package rather than being silently copied into
    /// both accept and reject views.
    /// </summary>
    private static DocDefaultsStyleProjection? TryCreateDocDefaultsStyleProjection(
        WordprocessingDocument leftDocument, WordprocessingDocument rightDocument, RenderState state)
    {
        if (state.Settings.PreserveInputRevisions)
            return null;

        var leftMain = leftDocument.MainDocumentPart;
        var rightMain = rightDocument.MainDocumentPart;
        var leftStyles = leftMain?.StyleDefinitionsPart?.GetXDocument().Root;
        var rightStyles = rightMain?.StyleDefinitionsPart?.GetXDocument().Root;
        // The blanket consumer gates encode observed Word behavior, not just caution: an
        // experiment that removed them projected docDefaults deltas onto dozens of documents whose
        // oracles carry an EMPTY updated style — Word does not run this equal-definitions
        // projection for theme-referencing or consumer-bearing documents (it normalizes the output
        // docDefaults to its stock and absorbs the delta silently). Styles whose DEFINITIONS
        // differ take the raw-payload branch regardless of these gates, and that branch carries
        // the docDefaults delta materializations.
        if (leftMain is null || rightMain is null || leftStyles is null || rightStyles is null ||
            leftMain.GlossaryDocumentPart is not null ||
            DocDefaultsPayloadsEqual(leftStyles, rightStyles) ||
            !PartsEqual(leftMain.ThemePart, rightMain.ThemePart) ||
            !PartsEqual(leftMain.NumberingDefinitionsPart, rightMain.NumberingDefinitionsPart) ||
            !PartsEqual(leftMain.DocumentSettingsPart, rightMain.DocumentSettingsPart) ||
            HasThemeReference(leftStyles) || HasThemeReference(rightStyles) ||
            HasUnsafePresentationConsumer(state.Left) || HasUnsafePresentationConsumer(state.Right))
            return null;

        var candidates = CollectUsedStyleIdentities(state.Left);
        candidates.UnionWith(CollectUsedStyleIdentities(state.Right));
        candidates.RemoveWhere(identity => !StyleChainIsSharedAndResolvable(leftStyles, rightStyles, identity));
        return candidates.Count == 0 ? null : new DocDefaultsStyleProjection(candidates);
    }

    private static bool DocDefaultsPayloadsEqual(XElement leftStyles, XElement rightStyles)
    {
        XElement Payload(XElement styles) => new XElement(W.docDefaults,
            new XElement(W.pPrDefault,
                new XElement(W.pPr, WordStockDocDefaults.ParagraphProperties(styles)?.Elements())),
            new XElement(W.rPrDefault,
                new XElement(W.rPr, styles.Element(W.docDefaults)?.Element(W.rPrDefault)?.Element(W.rPr)?.Elements())));
        var left = Payload(leftStyles);
        var right = Payload(rightStyles);
        StripStyleNoise(left);
        StripStyleNoise(right);
        return XNode.DeepEquals(left, right);
    }

    /// <summary>Whether two parts hold the same content: the same bytes, or the same markup however each was written
    /// (issue #1941). A part that does not read as XML is the same only byte for byte.</summary>
    private static bool PartsEqual(OpenXmlPart? left, OpenXmlPart? right)
    {
        if (left is null || right is null)
            return left is null && right is null;
        using (var leftStream = left.GetStream(FileMode.Open, FileAccess.Read))
        using (var rightStream = right.GetStream(FileMode.Open, FileAccess.Read))
        {
            while (true)
            {
                int a = leftStream.ReadByte();
                int b = rightStream.ReadByte();
                if (a != b)
                    break;
                if (a < 0)
                    return true;
            }
        }
        // Parsed afresh rather than through GetXDocument, which would leave a cached copy on an input package's part.
        static XElement? Markup(OpenXmlPart part)
        {
            using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            try { return XDocument.Load(stream).Root; }
            catch (System.Xml.XmlException) { return null; }
        }
        return Markup(left) is { } l && Markup(right) is { } r && IrHasher.SameMarkup(l, r);
    }

    private static bool HasThemeReference(XElement root) => root.DescendantsAndSelf().Attributes()
        .Any(attribute => attribute.Name.LocalName.IndexOf("theme", StringComparison.OrdinalIgnoreCase) >= 0);

    private static bool HasUnsafePresentationConsumer(IrDocument document, bool allowTables = false, bool allowNumbering = false)
    {
        // This first style-level slice deliberately avoids shapes whose effective appearance includes a higher
        // precedence layer (table conditional styles and list labels), an independent package graph (drawing),
        // or an envelope that needs its own structural revision. Fields use the ordinary paragraph/run
        // cascade; their structural revisions are handled independently of this formatting projection.
        var unsafeNames = new HashSet<string>(StringComparer.Ordinal)
        {
            "tbl", "numPr", "drawing", "pict", "txbxContent",
            "sdt", "smartTag",
        };
        return document.Sources.Values.Any(source => source.Root?.DescendantsAndSelf().Any(element =>
            element.Name.Namespace == W.w && unsafeNames.Contains(element.Name.LocalName) &&
            !(allowTables && element.Name == W.tbl) &&
            !(allowNumbering && element.Name == W.numPr)) == true) ||
            document.Sources.Values.Any(source => source.Root is not null && HasThemeReference(source.Root));
    }

    private static HashSet<StyleIdentity> CollectUsedStyleIdentities(IrDocument document)
    {
        var identities = new HashSet<StyleIdentity>();
        foreach (var paragraph in document.AnchorIndex.Values.OfType<IrParagraph>())
        {
            var paragraphStyle = paragraph.Format.StyleId ?? document.Styles.DefaultParagraphStyleId;
            if (!string.IsNullOrEmpty(paragraphStyle))
                identities.Add(new StyleIdentity("paragraph", paragraphStyle));
            CollectInlineCharacterStyles(paragraph.Inlines, identities);
        }

        // Most run-like IR nodes preserve their character style through IrFormat, but a break or note-reference
        // run can legally own w:rStyle without carrying an IrFormat. Source XML is retained by the renderer and
        // represents the accepted view, so supplement the IR scan with its direct live style references rather
        // than overlooking a visible consumer of the projected defaults.
        foreach (var source in document.Sources.Values)
        foreach (var styleRef in source.Descendants().Where(element =>
                     element.Name == W.pStyle || element.Name == W.rStyle))
        {
            if (styleRef.Ancestors().Any(ancestor =>
                    ancestor.Name == W.pPrChange || ancestor.Name == W.rPrChange))
                continue;
            var styleId = (string?)styleRef.Attribute(W.val);
            if (!string.IsNullOrEmpty(styleId))
                identities.Add(new StyleIdentity(styleRef.Name == W.pStyle ? "paragraph" : "character", styleId));
        }
        return identities;
    }

    private static void CollectInlineCharacterStyles(IEnumerable<IrInline> inlines, HashSet<StyleIdentity> identities)
    {
        foreach (var inline in inlines)
        {
            switch (inline)
            {
                case IrTextRun text when !string.IsNullOrEmpty(text.Format.StyleId):
                    identities.Add(new StyleIdentity("character", text.Format.StyleId));
                    break;
                case IrTab tab when !string.IsNullOrEmpty(tab.Format.StyleId):
                    identities.Add(new StyleIdentity("character", tab.Format.StyleId));
                    break;
                case IrHyperlink hyperlink:
                    CollectInlineCharacterStyles(hyperlink.Inlines, identities);
                    break;
                case IrFieldRun field:
                    CollectInlineCharacterStyles(field.CachedResult, identities);
                    break;
            }
        }
    }

    /// <summary>Prove that a used style and every same-type ancestor can be safely materialized. Existing
    /// property history must remain verbatim, and numbered styles need their own label-level revision model,
    /// so either condition deliberately excludes the chain from this first projection slice.</summary>
    private static bool StyleChainIsSharedAndResolvable(
        XElement leftStyles, XElement rightStyles, StyleIdentity identity)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        string? current = identity.Id;
        for (int depth = 0; current is not null && depth < 16; depth++)
        {
            if (!seen.Add(current))
                return false;
            var left = leftStyles.Elements(W.style).Where(style =>
                string.Equals((string?)style.Attribute(W.type), identity.Type, StringComparison.Ordinal) &&
                string.Equals((string?)style.Attribute(W.styleId), current, StringComparison.Ordinal)).ToList();
            var right = rightStyles.Elements(W.style).Where(style =>
                string.Equals((string?)style.Attribute(W.type), identity.Type, StringComparison.Ordinal) &&
                string.Equals((string?)style.Attribute(W.styleId), current, StringComparison.Ordinal)).ToList();
            if (left.Count != 1 || right.Count != 1 ||
                !StyleCascadeMetadataEqual(left[0], right[0]) ||
                HasStylePropertyRevisions(left[0]) || HasStylePropertyRevisions(right[0]) ||
                left[0].Descendants(W.numPr).Any() || right[0].Descendants(W.numPr).Any())
                return false;
            current = (string?)left[0].Element(W.basedOn)?.Attribute(W.val);
        }
        return current is null;
    }

    /// <summary>
    /// Return the special Word-style provenance mode only when the comparison is a literal full
    /// replacement of the main body, the LEFT has neither docDefaults nor a default paragraph style,
    /// and every paragraph in every LEFT story names a fully resolvable LEFT paragraph-style chain.
    /// Those conditions make a right-only default style observationally unreachable after reject, so
    /// its tracked style projection cannot alter LEFT body content or direct formatting.
    /// </summary>
    private static InsertedStyleNormalization? TryCreateInsertedStyleNormalization(
        IrEditScript script, RenderState state, MainDocumentPart main, MainDocumentPart? rightMain)
    {
        // Notes and headers/footers are global-style consumers too. Keep this compatibility path
        // main-body-only until their right-only style provenance has a separately proven projection.
        // The renderer preserves the glossary part untouched. Until its style reachability is
        // explicitly modeled, a right default must not be allowed to change its rejected view.
        // A story whose blocks all match, listed only because its bookmarks or comment ranges between blocks
        // differ (issue #1174), is rebuilt in place from equal blocks: it consumes styles exactly as the unchanged
        // story the gate already admits does. (Its reference binding only re-selects the same part.)
        static bool MarkersOnly(IrHeaderFooterDiff story) =>
            story.Ops.Count > 0 && story.Ops.All(op => op.Kind == IrEditOpKind.EqualBlock) && !story.CloneLeftPart;
        if (main.GlossaryDocumentPart is not null ||
            script.NoteOps is not null || script.HeaderFooterOps?.All(MarkersOnly) == false ||
            !IsPureFullBodyReplacement(script, state) ||
            !LeftLacksDefaultsAndDefaultParagraphStyle(main) ||
            !AllLeftStoryParagraphStylesResolveWithinLeftStyles(main))
            return null;

        var directlyUsedStyleIds = new HashSet<string>(StringComparer.Ordinal);
        bool usesImplicitDefault = false;
        foreach (var op in script.Operations)
        {
            if (op.Kind != IrEditOpKind.InsertBlock || IsSectionBreakOp(op, state))
                continue;
            var source = SourceElement(op.RightAnchor, state.RightSource);
            if (source is null)
                return null; // Provenance is load-bearing for the guard as well as the renderer.
            foreach (var paragraph in source.DescendantsAndSelf(W.p))
            {
                var styleId = (string?)paragraph.Element(W.pPr)?.Element(W.pStyle)?.Attribute(W.val);
                if (string.IsNullOrEmpty(styleId))
                    usesImplicitDefault = true;
                else
                    directlyUsedStyleIds.Add(styleId);
            }
        }

        if (directlyUsedStyleIds.Count == 0 && !usesImplicitDefault)
            return null;

        // A direct pStyle can inherit all visible formatting from right-only ancestors. Resolve the
        // whole same-type chain now, while the untouched RIGHT styles part is available; ambiguity,
        // a missing node, a cycle, or a cross-type hop makes this special projection unsafe.
        var leftStylesRoot = main.StyleDefinitionsPart?.GetXDocument().Root;
        var rightStylesRoot = rightMain?.StyleDefinitionsPart?.GetXDocument().Root;
        return leftStylesRoot is not null && rightStylesRoot is not null &&
            TryResolveUsedRightParagraphStyleClosure(
                leftStylesRoot, rightStylesRoot, directlyUsedStyleIds, usesImplicitDefault, out var usedStyleIds)
            ? new InsertedStyleNormalization(usedStyleIds)
            : null;
    }

    private static bool TryResolveUsedRightParagraphStyleClosure(
        XElement leftStylesRoot, XElement stylesRoot, IReadOnlyCollection<string> directlyUsedStyleIds,
        bool usesImplicitDefault,
        out HashSet<string> usedStyleIds)
    {
        usedStyleIds = new HashSet<string>(StringComparer.Ordinal);

        // Style ids are package-global. Refuse an ambiguous id even if its duplicate is a different
        // type: a malformed package can otherwise bind a basedOn edge differently after style copy.
        var stylesById = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var style in stylesRoot.Elements(W.style))
        {
            var styleId = (string?)style.Attribute(W.styleId);
            if (string.IsNullOrEmpty(styleId))
                continue;
            if (!stylesById.TryAdd(styleId, style))
                return false;
        }

        var roots = new HashSet<string>(directlyUsedStyleIds, StringComparer.Ordinal);
        if (usesImplicitDefault)
        {
            var defaults = stylesById
                .Where(pair => string.Equals((string?)pair.Value.Attribute(W.type), "paragraph", StringComparison.Ordinal) &&
                    IsOn((string?)pair.Value.Attribute(W._default)))
                .Select(pair => pair.Key)
                .ToList();
            if (defaults.Count != 1)
                return false;
            roots.Add(defaults[0]);
        }

        foreach (var styleId in roots)
            if (!TryAddRightParagraphStyleChain(styleId, stylesById, usedStyleIds))
                return false;

        // styleId is package-global. A right paragraph style whose id any LEFT style holds is either
        // tracked against that style or, when the left style has another type, moved to a fresh id
        // (issue #1184). Decline the exceptional projection rather than making either case carry a
        // retained default or synthesized property revisions.
        var leftStyleIds = leftStylesRoot.Elements(W.style)
            .Select(style => (string?)style.Attribute(W.styleId))
            .Where(styleId => !string.IsNullOrEmpty(styleId))
            .Cast<string>()
            .ToHashSet(StringComparer.Ordinal);
        if (usedStyleIds.Overlaps(leftStyleIds))
            return false;
        return true;
    }

    private static bool TryAddRightParagraphStyleChain(
        string styleId, IReadOnlyDictionary<string, XElement> stylesById, HashSet<string> usedStyleIds)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var currentId = styleId;
        while (true)
        {
            if (!seen.Add(currentId) || !stylesById.TryGetValue(currentId, out var style) ||
                !string.Equals((string?)style.Attribute(W.type), "paragraph", StringComparison.Ordinal))
                return false;

            usedStyleIds.Add(currentId);
            var basedOn = style.Element(W.basedOn);
            if (basedOn is null)
                return true;

            var basedOnStyleId = (string?)basedOn.Attribute(W.val);
            if (string.IsNullOrEmpty(basedOnStyleId))
                return false;
            currentId = basedOnStyleId;
        }
    }

    /// <summary>Strictly prove that every non-section main-body block is either deleted from LEFT or
    /// inserted from RIGHT, exactly once. A paired/modified/moved block is intentionally disqualifying:
    /// it could still observe a style on both accept and reject.</summary>
    private static bool IsPureFullBodyReplacement(IrEditScript script, RenderState state)
    {
        var leftAnchors = state.Left.Body.Blocks
            .Where(b => b is not IrSectionBreak)
            .Select(b => b.Anchor.ToString())
            .ToHashSet(StringComparer.Ordinal);
        var rightAnchors = state.RightSource.Body.Blocks
            .Where(b => b is not IrSectionBreak)
            .Select(b => b.Anchor.ToString())
            .ToHashSet(StringComparer.Ordinal);
        if (leftAnchors.Count == 0 || rightAnchors.Count == 0)
            return false;

        var deleted = new HashSet<string>(StringComparer.Ordinal);
        var inserted = new HashSet<string>(StringComparer.Ordinal);
        foreach (var op in script.Operations)
        {
            if (IsSectionBreakOp(op, state))
                continue;
            switch (op.Kind)
            {
                case IrEditOpKind.DeleteBlock when op.LeftAnchor is { } left && op.RightAnchor is null:
                    if (!leftAnchors.Contains(left) || !deleted.Add(left))
                        return false;
                    break;
                case IrEditOpKind.InsertBlock when op.RightAnchor is { } right && op.LeftAnchor is null:
                    if (!rightAnchors.Contains(right) || !inserted.Add(right))
                        return false;
                    break;
                default:
                    return false;
            }
        }
        return deleted.SetEquals(leftAnchors) && inserted.SetEquals(rightAnchors);
    }

    /// <summary>The compatibility projection is valid only when the left styles part is present but
    /// has neither docDefaults nor a default paragraph style. Missing a styles part takes the existing
    /// stock-default backfill path instead; it has no right-style copy surface to normalize.</summary>
    private static bool LeftLacksDefaultsAndDefaultParagraphStyle(MainDocumentPart main)
    {
        var root = main.StyleDefinitionsPart?.GetXDocument().Root;
        return root is not null && root.Element(W.docDefaults) is null &&
            !root.Elements(W.style).Any(style =>
                ((string?)style.Attribute(W.type) is null or "paragraph") &&
                IsOn((string?)style.Attribute(W._default)));
    }

    /// <summary>Scan the same text stories the reader/revision processor understands. Every LEFT
    /// paragraph style must resolve entirely within the original LEFT styles part: a missing node,
    /// cycle, type mismatch, malformed basedOn, or default-style dependency could otherwise become
    /// observable when the right style universe is copied into the rejected package.</summary>
    private static bool AllLeftStoryParagraphStylesResolveWithinLeftStyles(MainDocumentPart main)
    {
        var stylesRoot = main.StyleDefinitionsPart?.GetXDocument().Root;
        if (stylesRoot is null)
            return false;

        // Style ids are package-global across types. Ambiguous duplicate ids could resolve to a
        // different definition after right-only styles are copied, so this deliberately declines.
        var stylesById = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var style in stylesRoot.Elements(W.style))
        {
            var styleId = (string?)style.Attribute(W.styleId);
            if (string.IsNullOrEmpty(styleId))
                continue;
            if (!stylesById.TryAdd(styleId, style))
                return false;
        }

        foreach (var part in StyleIdCollisions.StoryParts(main))
        {
            var root = part.GetXDocument().Root;
            if (root is null)
                return false;
            foreach (var paragraph in root.DescendantsAndSelf(W.p))
            {
                var styleId = (string?)paragraph.Element(W.pPr)?.Element(W.pStyle)?.Attribute(W.val);
                if (string.IsNullOrEmpty(styleId) ||
                    !ResolvesLeftParagraphStyleChain(styleId, stylesById))
                    return false;
            }
        }
        return true;
    }

    private static bool ResolvesLeftParagraphStyleChain(
        string styleId, IReadOnlyDictionary<string, XElement> stylesById)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var currentId = styleId;
        while (true)
        {
            if (!seen.Add(currentId) || !stylesById.TryGetValue(currentId, out var style) ||
                !string.Equals((string?)style.Attribute(W.type), "paragraph", StringComparison.Ordinal) ||
                IsOn((string?)style.Attribute(W._default)))
                return false;

            var basedOn = style.Element(W.basedOn);
            if (basedOn is null)
                return true;

            var basedOnStyleId = (string?)basedOn.Attribute(W.val);
            if (string.IsNullOrEmpty(basedOnStyleId))
                return false;
            currentId = basedOnStyleId;
        }
    }

    private static bool IsOn(string? value) =>
        string.Equals(value, "1", StringComparison.Ordinal) ||
        string.Equals(value, "true", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(value, "on", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Mirror Word compare's style-definition treatment into the LEFT-based output package (decoded
    /// from Word's compare output — see DocxDiffStyleProvenanceTests): keep the left styles
    /// part (docDefaults et al.), copy right-only styles, and rewrite every shared style whose RAW
    /// definition formatting differs (rsid noise ignored) to the right's EFFECTIVE formatting
    /// (docDefaults + basedOn chain + own definition), with the left effective payload archived in a
    /// tracked <c>w:rPrChange</c>/<c>w:pPrChange</c>. A narrowly proven docDefaults-only plan applies
    /// the same reversible projection to eligible raw-equal styles. This lets the redline render with
    /// the revised look while Reject restores the original, without copying an untrackable package
    /// part. No-ops gracefully when either side lacks a styles part.
    /// </summary>
    private static HashSet<StyleIdentity> TrackStyleDefinitionChanges(
        WordprocessingDocument wDoc, WordprocessingDocument wDocRight, RenderState state,
        InsertedStyleNormalization? insertedStyleNormalization, bool leftHadTheme,
        DocDefaultsStyleProjection? docDefaultsStyleProjection, StyleIdRemap styleIdRemap)
    {
        var rightImportedStyles = new HashSet<StyleIdentity>();
        var crossTypeImports = new List<(XElement Style, string Type, string Id)>();
        var importedStyles = new List<XElement>();
        var importedParagraphStyles = new List<(XElement Style, string Id)>();
        if (wDoc.MainDocumentPart?.StyleDefinitionsPart is not { } leftStyles ||
            wDocRight.MainDocumentPart?.StyleDefinitionsPart is not { } rightStyles)
            return rightImportedStyles;

        var outXDoc = leftStyles.GetXDocument();
        if (outXDoc.Root is not { } root || rightStyles.GetXDocument().Root is not { } rightRoot)
            return rightImportedStyles;
        var leftOriginalRoot = new XElement(root);   // frozen snapshot for left-effective resolution
        var changedStyleParents = rightRoot.Elements(W.style).Where(rightStyle =>
        {
            var leftStyle = StyleIdCollisions.FindStyle(leftOriginalRoot,
                StyleIdCollisions.TypeOf(rightStyle), (string?)rightStyle.Attribute(W.styleId));
            return leftStyle is not null &&
                (string?)leftStyle.Element(W.basedOn)?.Attribute(W.val) !=
                (string?)rightStyle.Element(W.basedOn)?.Attribute(W.val);
        }).Select(style => new StyleIdentity(StyleIdCollisions.TypeOf(style),
            (string?)style.Attribute(W.styleId) ?? "")).ToHashSet();
        var stockDocDefaults = insertedStyleNormalization is null
            ? null
            : XElement.Parse(leftHadTheme ? WordStockDocDefaults.ClassicXml : WordStockDocDefaults.ModernXml);

        // Right styles whose id a left style of another type holds, and that something entering the output
        // uses (issue #1184); the rest of them are left out, as Word's compare does.
        var usedCrossTypeStyles = StyleIdCollisions.UsedCollidingStyles(leftOriginalRoot, rightRoot,
            wDocRight.MainDocumentPart!.NumberingDefinitionsPart?.GetXDocument().Root,
            StyleIdCollisions.StoryRoots(wDoc.MainDocumentPart!));

        foreach (var rightStyle in rightRoot.Elements(W.style))
        {
            // A style without w:type is a paragraph style; every same-type lookup below uses that default.
            var type = StyleIdCollisions.TypeOf(rightStyle);
            var styleId = (string?)rightStyle.Attribute(W.styleId);
            var leftStyle = StyleIdCollisions.FindStyle(root, type, styleId);
            if (leftStyle is null)
            {
                // The id is taken by a left style of another type: the left style keeps it. A used right style
                // is imported here under its own id, so the type-qualified lookups below find it, and moved to
                // a fresh id once every style is final.
                bool crossType = StyleIdCollisions.IdHeldByAnotherType(root, type, styleId);
                if (crossType && !usedCrossTypeStyles.Contains(rightStyle))
                    continue;
                var cloned = new XElement(rightStyle);
                importedStyles.Add(cloned);
                if (crossType)
                    crossTypeImports.Add((cloned, type, styleId!));
                bool usedInsertedParagraphStyle = styleId is not null && type == "paragraph" &&
                    insertedStyleNormalization is not null &&
                    insertedStyleNormalization.Uses(styleId);
                // RawStylePayload deliberately strips these markers; never send a pre-existing input
                // style revision through that path. Keep this individual used style verbatim while
                // still normalizing other independently-safe members of the same basedOn closure.
                bool preservesInputPropertyRevisions = usedInsertedParagraphStyle &&
                    HasStylePropertyRevisions(rightStyle);
                if (usedInsertedParagraphStyle && !preservesInputPropertyRevisions)
                {
                    NormalizeInsertedParagraphStyle(cloned, rightStyle, stockDocDefaults!, state);
                }
                else if (!preservesInputPropertyRevisions)
                {
                    // In the general path the LEFT's default paragraph style remains authoritative.
                    // The exceptional normalized path above retains a right default only after proving
                    // every LEFT story paragraph names a style explicitly. A used default with an
                    // input property revision is also retained: stripping its default flag would
                    // change the source revision's reachability before it can be preserved.
                    cloned.Attribute(W._default)?.Remove();
                    // An imported right-only paragraph style lives under the LEFT docDefaults from now
                    // on; it is expressed there in a second pass once every style's payload is final
                    // (see ExpressImportedStyleUnderLeftDefaults).
                    if (string.Equals(type, "paragraph", StringComparison.Ordinal) && styleId is not null)
                        importedParagraphStyles.Add((cloned, styleId));
                }
                root.Add(cloned);
                if (styleId is not null)
                    rightImportedStyles.Add(new StyleIdentity(type, styleId));
                continue;
            }
            if (styleId is null)
                continue;

            // basedOn itself has no native property revision. Freeze the two effective payloads
            // on the style whose parent changed, so descendants keep inheriting from that style
            // and rejection can restore the old appearance without switching package metadata.
            if (type == "paragraph" &&
                StyleChainContainsChangedParent(leftOriginalRoot, type, styleId, changedStyleParents))
            {
                TrackStyleParentChange(leftStyle, leftOriginalRoot, rightRoot, type, styleId, state);
                continue;
            }

            if (StyleDefinitionPayloadsEqual(leftStyle, rightStyle))
            {
                if (docDefaultsStyleProjection?.Includes(type, styleId) == true &&
                    StyleCascadeMetadataEqual(leftStyle, rightStyle))
                    ApplyDocDefaultsStyleProjection(leftStyle, leftOriginalRoot, rightRoot, type, styleId, state);
                continue;
            }

            // Payload provenance decoded from the oracle: the PARAGRAPH side stays at RAW definition
            // payloads — Word's updated Normal carries an EMPTY current pPr (docDefaults spacing is
            // NOT materialized into the style; doing so outranks table-style conditional spacing and
            // inflates every styled table's rows) — while the RUN side materializes the resolved
            // (docDefaults + basedOn chain) fonts/size, exactly as Word writes them.
            var rightRawPPr = RawStylePayload(W.pPr, rightStyle);
            var leftRawPPr = RawStylePayload(W.pPr, leftStyle);
            var (rightEffPPr, rightRPr) = ResolveEffectiveStyleFormatting(rightRoot, type, styleId);
            var (_, leftRPr) = ResolveEffectiveStyleFormatting(leftOriginalRoot, type, styleId);

            // The package retains the LEFT docDefaults, so the CURRENT payload must state the
            // docDefaults DELTA both ways: a left declaration the right leaves at built-ins gets an
            // explicit neutralizer, and a right docDefaults declaration the left lacks (or values
            // differently) is materialized in. The raw pPr provenance is otherwise unchanged.
            if (string.Equals(type, "paragraph", StringComparison.Ordinal))
            {
                AddDocDefaultsNeutralizers(rightRawPPr,
                    LeftDocDefaultsProps(leftOriginalRoot, paragraphAxis: true), rightEffPPr, paragraphAxis: true,
                    LeftDocDefaultsProps(rightRoot, paragraphAxis: true));
                MaterializeRightDocDefaults(rightRawPPr,
                    LeftDocDefaultsProps(leftOriginalRoot, paragraphAxis: true),
                    LeftDocDefaultsProps(rightRoot, paragraphAxis: true));
                NormalizeStylePropertyOrder(rightRawPPr, StylePPrChildOrder);
            }
            AddDocDefaultsNeutralizers(rightRPr,
                LeftDocDefaultsProps(leftOriginalRoot, paragraphAxis: false), rightRPr, paragraphAxis: false);
            NormalizeStylePropertyOrder(rightRPr, StyleRPrChildOrder);

            leftStyle.Elements(W.pPr).Remove();
            leftStyle.Elements(W.rPr).Remove();
            var newPPr = new XElement(W.pPr, rightRawPPr.Elements(),
                new XElement(W.pPrChange, state.RevisionAttributes(),
                    new XElement(W.pPr, leftRawPPr.Elements())));
            var newRPr = new XElement(W.rPr, rightRPr.Elements(),
                new XElement(W.rPrChange, state.RevisionAttributes(),
                    new XElement(W.rPr, leftRPr.Elements())));
            // Schema: pPr precedes rPr, both after the leading metadata children and before any
            // table-style children (w:tblPr/w:trPr/w:tcPr/w:tblStylePr).
            var anchor = leftStyle.Elements().FirstOrDefault(e =>
                e.Name == W.tblPr || e.Name == W.trPr || e.Name == W.tcPr || e.Name == W.tblStylePr);
            if (anchor is null)
            {
                leftStyle.Add(newPPr);
                leftStyle.Add(newRPr);
            }
            else
            {
                anchor.AddBeforeSelf(newPPr);
                anchor.AddBeforeSelf(newRPr);
            }
        }
        // Decoded from Word's compare output: the docDefaults delta is stated ONCE along a style
        // chain. When the default paragraph style was updated above, its payload carries the delta
        // and an imported style based on it inherits it — Word writes nothing more on the import.
        // Only when no ancestor in the OUTPUT chain states an attribute does the imported style state
        // it itself (an imported heading under an untouched Normal is written with line=259 explicit
        // and the left's after=200 neutralized). Parents first, so a chain of imports resolves in order.
        foreach (var (style, id) in importedParagraphStyles
                     .OrderBy(entry => StyleChainDepth(root, entry.Id)))
            ExpressImportedStyleUnderLeftDefaults(style, rightRoot, leftOriginalRoot, root, "paragraph", id);

        if (state.ImplicitParagraphStyle is { } implicitStyle)
            root.Add(new XElement(implicitStyle));

        foreach (var (style, type, id) in crossTypeImports)
        {
            var freshId = StyleIdCollisions.FreshId(id, new[] { root, rightRoot }, styleIdRemap.FreshIds);
            style.SetAttributeValue(W.styleId, freshId);
            styleIdRemap.Add(type, id, freshId);
            // Right-side lookups (numbering usage) know the style by its right id, output-side ones
            // (numbering rebind) by the fresh one.
            rightImportedStyles.Add(new StyleIdentity(type, freshId));
        }
        // Only the copied right styles: a left style's own references stay as the left wrote them.
        foreach (var imported in importedStyles)
            styleIdRemap.Apply(imported);
        leftStyles.PutXDocument();
        styleIdRemap.Apply(StyleIdCollisions.StoryParts(wDoc.MainDocumentPart!));
        return rightImportedStyles;
    }

    private static bool StyleChainContainsChangedParent(
        XElement root, string type, string styleId, HashSet<StyleIdentity> changedParents)
    {
        if (changedParents.Count == 0)
            return false;
        var seen = new HashSet<string>(StringComparer.Ordinal);
        string? id = styleId;
        while (id is not null && seen.Add(id))
        {
            if (changedParents.Contains(new StyleIdentity(type, id)))
                return true;
            var style = StyleIdCollisions.FindStyle(root, type, id);
            id = (string?)style?.Element(W.basedOn)?.Attribute(W.val);
        }
        return false;
    }

    private static void TrackStyleParentChange(
        XElement outputStyle, XElement leftRoot, XElement rightRoot,
        string type, string styleId, RenderState state)
    {
        var retainedRunDefaults = LeftDocDefaultsProps(leftRoot, paragraphAxis: false) ?? new XElement(W.rPr);
        var (leftPPr, leftRPr) = ResolveEffectiveStyleFormatting(leftRoot, type, styleId, retainedRunDefaults);
        var (rightPPr, rightRPr) = ResolveEffectiveStyleFormatting(rightRoot, type, styleId, retainedRunDefaults);
        NormalizeStylePropertyOrder(leftPPr, StylePPrChildOrder);
        NormalizeStylePropertyOrder(rightPPr, StylePPrChildOrder);
        NormalizeStylePropertyOrder(leftRPr, StyleRPrChildOrder);
        NormalizeStylePropertyOrder(rightRPr, StyleRPrChildOrder);
        bool paragraphChanged = type == "paragraph" && !IrHasher.SameMarkup(leftPPr, rightPPr);
        bool runChanged = !IrHasher.SameMarkup(leftRPr, rightRPr);
        if (!paragraphChanged && !runChanged)
            return;

        // Keeping the old edge would leak any old inherited property absent from the new parent
        // into Accept. Removing it is safe only with BOTH effective states materialized, including
        // an unchanged axis. The graph is frozen here; the native revisions own its appearance.
        outputStyle.Elements(W.basedOn).Remove();
        AddDocDefaultsNeutralizers(rightPPr, LeftDocDefaultsProps(leftRoot, paragraphAxis: true),
            rightPPr, paragraphAxis: true, LeftDocDefaultsProps(rightRoot, paragraphAxis: true));
        AddDocDefaultsNeutralizers(rightRPr, LeftDocDefaultsProps(leftRoot, paragraphAxis: false),
            rightRPr, paragraphAxis: false);
        NormalizeStylePropertyOrder(rightPPr, StylePPrChildOrder);
        NormalizeStylePropertyOrder(rightRPr, StyleRPrChildOrder);
        // Archive both slices, as ApplyDocDefaultsStyleProjection does: Word's Reject All resets an
        // unarchived style slice to its built-ins.
        rightPPr.Add(new XElement(W.pPrChange, state.RevisionAttributes(), new XElement(leftPPr)));
        rightRPr.Add(new XElement(W.rPrChange, state.RevisionAttributes(), new XElement(leftRPr)));
        ReplaceStyleProperties(outputStyle, type == "paragraph" ? rightPPr : null, rightRPr);
    }

    /// <summary>
    /// Materialize a docDefaults-only presentation delta into one shared style definition. The package still
    /// carries LEFT docDefaults, so the current effective properties must be made direct on the style for the
    /// accepted view; the LEFT effective properties inside the native property-change marker restore Reject.
    /// Character styles can own run properties only, while paragraph styles safely own both slices.
    /// </summary>
    private static void ApplyDocDefaultsStyleProjection(
        XElement outputStyle, XElement leftStylesRoot, XElement rightStylesRoot,
        string? type, string styleId, RenderState state)
    {
        var (leftPPr, leftRPr) = ResolveEffectiveStyleFormatting(leftStylesRoot, type, styleId);
        var (rightPPr, rightRPr) = ResolveEffectiveStyleFormatting(rightStylesRoot, type, styleId);
        NormalizeStylePropertyOrder(leftPPr, StylePPrChildOrder);
        NormalizeStylePropertyOrder(rightPPr, StylePPrChildOrder);
        NormalizeStylePropertyOrder(leftRPr, StyleRPrChildOrder);
        NormalizeStylePropertyOrder(rightRPr, StyleRPrChildOrder);

        bool projectPPr = string.Equals(type, "paragraph", StringComparison.Ordinal);
        bool projectRPr = projectPPr || string.Equals(type, "character", StringComparison.Ordinal);
        if (!(projectPPr && !IrHasher.SameMarkup(leftPPr, rightPPr)) &&
            !(projectRPr && !IrHasher.SameMarkup(leftRPr, rightRPr)))
            return;
        // Once a style is revised, every slice it owns is archived, unchanged ones included: Word's Reject
        // All restores a style from its pPrChange and rPrChange together and resets a slice that has no
        // marker to Word's built-ins (a spacing-only revision came back with 10 pt text; issue #1576).

        XElement? currentPPr = null;
        if (projectPPr)
        {
            currentPPr = new XElement(rightPPr);
            AddDocDefaultsNeutralizers(currentPPr,
                LeftDocDefaultsProps(leftStylesRoot, paragraphAxis: true), rightPPr, paragraphAxis: true,
                LeftDocDefaultsProps(rightStylesRoot, paragraphAxis: true));
            NormalizeStylePropertyOrder(currentPPr, StylePPrChildOrder);
            currentPPr.Add(new XElement(W.pPrChange, state.RevisionAttributes(), new XElement(leftPPr)));
        }

        XElement? currentRPr = null;
        if (projectRPr)
        {
            currentRPr = new XElement(rightRPr);
            AddDocDefaultsNeutralizers(currentRPr,
                LeftDocDefaultsProps(leftStylesRoot, paragraphAxis: false), rightRPr, paragraphAxis: false);
            NormalizeStylePropertyOrder(currentRPr, StyleRPrChildOrder);
            currentRPr.Add(new XElement(W.rPrChange, state.RevisionAttributes(), new XElement(leftRPr)));
        }

        ReplaceStyleProperties(outputStyle, currentPPr, currentRPr);
    }

    /// <summary>
    /// LEFT docDefaults declarations that the RIGHT leaves at built-in defaults would otherwise keep
    /// ruling the accepted view through the retained LEFT docDefaults part. Word materializes the
    /// built-in default into the updated style's CURRENT payload for exactly those properties
    /// (oracle-decoded: spacing → 0/240/auto attribute-wise, kern → 0, ligatures → none). Properties
    /// without a confident built-in stay untouched — the leak is the pre-existing status quo there.
    /// </summary>
    /// <summary>
    /// State an imported right-only paragraph style's docDefaults delta on its own payload: the output
    /// keeps the LEFT docDefaults, so a right default the left values differently (or lacks) must be
    /// materialized, and a left default the right never declared must be neutralized — exactly the
    /// treatment an updated shared style receives. The paragraph side works on the RAW right payload
    /// (docDefaults spacing is never folded into a style wholesale); the run side takes the resolved
    /// right formatting the same way the updated-style branch does.
    /// </summary>
    private static void ExpressImportedStyleUnderLeftDefaults(
        XElement cloned, XElement rightRoot, XElement leftOriginalRoot, XElement outputRoot, string type, string styleId)
    {
        var (rightEffPPr, rightRPr) = ResolveEffectiveStyleFormatting(rightRoot, type, styleId);
        var pPr = cloned.Element(W.pPr);
        if (pPr is null)
        {
            pPr = new XElement(W.pPr);
            var rPrAnchor = cloned.Element(W.rPr);
            if (rPrAnchor is not null)
                rPrAnchor.AddBeforeSelf(pPr);
            else
                cloned.Add(pPr);
        }
        var leftDd = LeftDocDefaultsProps(leftOriginalRoot, paragraphAxis: true);
        var rightDd = LeftDocDefaultsProps(rightRoot, paragraphAxis: true);

        // Work on a probe that already carries everything the OUTPUT ancestor chain states, so the
        // delta is computed against what the imported style really inherits; then copy over only the
        // additions the probe gained beyond the style's own payload.
        var probe = new XElement(pPr);
        foreach (var ancestorPPr in OutputAncestorPPrs(outputRoot, cloned))
        {
            foreach (var el in ancestorPPr.Elements())
            {
                if (el.Name == W.pPrChange || el.Name == W.rPr)
                    continue;
                var mine = probe.Element(el.Name);
                if (mine is null)
                    probe.Add(new XElement(el));
                else if (el.Name == W.spacing)
                    foreach (var at in el.Attributes())
                        if (mine.Attribute(at.Name) is null)
                            mine.SetAttributeValue(at.Name, at.Value);
            }
        }
        var before = new XElement(probe);
        AddDocDefaultsNeutralizers(probe, leftDd, rightEffPPr, paragraphAxis: true, rightDd);
        MaterializeRightDocDefaults(probe, leftDd, rightDd);
        foreach (var el in probe.Elements())
        {
            var prior = before.Element(el.Name);
            if (prior is null)
            {
                if (pPr.Element(el.Name) is null)
                    pPr.Add(new XElement(el));
                continue;
            }
            if (el.Name != W.spacing)
                continue;
            var own = pPr.Element(W.spacing);
            foreach (var at in el.Attributes())
            {
                if (prior.Attribute(at.Name) is not null)
                    continue;
                own ??= AddSpacingElement(pPr);
                own.SetAttributeValue(at.Name, at.Value);
            }
        }
        NormalizeTwipsMeasures(pPr);
        NormalizeStylePropertyOrder(pPr, StylePPrChildOrder);
        if (!pPr.HasElements)
            pPr.Remove();

        AddDocDefaultsNeutralizers(rightRPr,
            LeftDocDefaultsProps(leftOriginalRoot, paragraphAxis: false), rightRPr, paragraphAxis: false);
        NormalizeStylePropertyOrder(rightRPr, StyleRPrChildOrder);
        cloned.Elements(W.rPr).Remove();
        if (rightRPr.HasElements)
            ReplaceStyleProperties(cloned, null, new XElement(W.rPr, rightRPr.Elements()));
    }

    private static XElement AddSpacingElement(XElement pPr)
    {
        var spacing = new XElement(W.spacing);
        pPr.Add(spacing);
        return spacing;
    }

    /// <summary>The <c>w:pPr</c> payloads of a style's <c>basedOn</c> ancestors in the output styles
    /// part, nearest first; a cycle or a missing ancestor ends the walk.</summary>
    private static IEnumerable<XElement> OutputAncestorPPrs(XElement outputRoot, XElement style)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var current = style;
        while ((string?)current.Element(W.basedOn)?.Attribute(W.val) is { } parentId && seen.Add(parentId))
        {
            var parent = StyleIdCollisions.FindStyle(outputRoot, "paragraph", parentId);
            if (parent is null)
                yield break;
            if (parent.Element(W.pPr) is { } pPr)
                yield return pPr;
            current = parent;
        }
    }

    /// <summary>Depth of a paragraph style's <c>basedOn</c> chain in the output styles part (0 for a root).</summary>
    private static int StyleChainDepth(XElement outputRoot, string styleId)
    {
        int depth = 0;
        var seen = new HashSet<string>(StringComparer.Ordinal) { styleId };
        var current = StyleIdCollisions.FindStyle(outputRoot, "paragraph", styleId);
        while (current is not null && (string?)current.Element(W.basedOn)?.Attribute(W.val) is { } parentId && seen.Add(parentId))
        {
            depth++;
            current = StyleIdCollisions.FindStyle(outputRoot, "paragraph", parentId);
        }
        return depth;
    }

    /// <summary>
    /// Rewrite universal measures ("12pt", "0.5in", "1.27cm") on a payload's <c>w:spacing</c> and
    /// <c>w:ind</c> attributes as plain twips, the form Word writes. A <c>w:line</c> under the
    /// <c>auto</c> rule is a 240ths-of-a-line count, so a unit suffix there is ambiguous to a renderer;
    /// the numeric twip value carries the author's intent (12.95pt = 259 = 1.08 lines) unambiguously.
    /// Values already in twips (or a percentage) are left untouched.
    /// </summary>
    private static void NormalizeTwipsMeasures(XElement props)
    {
        foreach (var el in props.Elements().Where(e => e.Name == W.spacing || e.Name == W.ind))
        {
            foreach (var at in el.Attributes().ToList())
            {
                var m = System.Text.RegularExpressions.Regex.Match(at.Value, @"^(-?\d+(?:\.\d+)?)(pt|in|cm|mm|pc|pi)$");
                if (!m.Success)
                    continue;
                double v = double.Parse(m.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
                double twips = m.Groups[2].Value switch
                {
                    "pt" => v * 20,
                    "in" => v * 1440,
                    "cm" => v * 567,
                    "mm" => v * 56.7,
                    _ => v * 240, // pc / pi (picas)
                };
                at.Value = ((long)Math.Round(twips)).ToString(System.Globalization.CultureInfo.InvariantCulture);
            }
        }
    }

    private static void AddDocDefaultsNeutralizers(
        XElement current, XElement? leftDocDefaultsProps, XElement rightEffectiveProps, bool paragraphAxis,
        XElement? rightDocDefaultsProps = null)
    {
        if (leftDocDefaultsProps is null)
            return;
        foreach (var declared in leftDocDefaultsProps.Elements())
        {
            var rightEffective = rightEffectiveProps.Element(declared.Name);
            var currentDeclared = current.Element(declared.Name);
            var rightDefault = rightDocDefaultsProps?.Element(declared.Name);
            if (paragraphAxis && declared.Name == W.spacing &&
                (rightEffective is not null || currentDeclared is not null || rightDefault is not null))
            {
                // Spacing attributes inherit one by one, so a right side that declares SOME of them
                // (typically line/lineRule) still lets the left docDefaults' other attributes
                // (typically after/before) through. Word neutralizes exactly those (decoded from its
                // compare output: a right whose defaults say only line=276 against a left saying
                // after=160 line=278 yields an updated Normal of after=0 line=276). An attribute the
                // RIGHT's own docDefaults declare is not left-only: it is materialized with the right's
                // value by MaterializeRightDocDefaults, never reset to a built-in here.
                var neutral = BuiltinDefaultFor(declared, paragraphAxis);
                if (neutral is null)
                    continue;
                var missing = neutral.Attributes()
                    .Where(a => rightEffective?.Attribute(a.Name) is null && currentDeclared?.Attribute(a.Name) is null &&
                                rightDefault?.Attribute(a.Name) is null)
                    .ToList();
                if (missing.Count == 0)
                    continue;
                if (currentDeclared is null)
                {
                    currentDeclared = new XElement(W.spacing);
                    current.Add(currentDeclared);
                }
                foreach (var a in missing)
                    currentDeclared.SetAttributeValue(a.Name, a.Value);
                continue;
            }
            if (rightEffective is not null || currentDeclared is not null)
                continue;
            var whole = BuiltinDefaultFor(declared, paragraphAxis);
            if (whole is not null)
                current.Add(whole);
        }
    }

    private static XElement? BuiltinDefaultFor(XElement declared, bool paragraphAxis)
    {
        if (paragraphAxis && declared.Name == W.spacing)
        {
            // Attribute-wise neutralization mirroring Word: only the attributes the left declared,
            // each at its built-in value. An unrecognized attribute means no confident neutralizer.
            var neutral = new XElement(W.spacing);
            // A namespace declaration is how the part was written, not a property (issue #1941).
            foreach (var at in declared.Attributes().Where(a => !a.IsNamespaceDeclaration))
            {
                string? value =
                    at.Name == W.line ? "240" :
                    at.Name == W.lineRule ? "auto" :
                    at.Name == W.before || at.Name == W.after ||
                    at.Name == W.beforeLines || at.Name == W.afterLines ||
                    at.Name == W.beforeAutospacing || at.Name == W.afterAutospacing ? "0" :
                    null;
                if (value is null)
                    return null;
                neutral.SetAttributeValue(at.Name, value);
            }
            return neutral;
        }
        if (!paragraphAxis && declared.Name == W.kern)
            return new XElement(W.kern, new XAttribute(W.val, "0"));
        if (!paragraphAxis && declared.Name == W14.ligatures)
            return new XElement(W14.ligatures, new XAttribute(W14.val, "none"));
        return null;
    }

    private static XElement? LeftDocDefaultsProps(XElement stylesRoot, bool paragraphAxis) => paragraphAxis
        ? WordStockDocDefaults.ParagraphProperties(stylesRoot)
        : stylesRoot.Element(W.docDefaults)?.Element(W.rPrDefault)?.Element(W.rPr);

    /// <summary>
    /// The mirror of <see cref="AddDocDefaultsNeutralizers"/>: a property the RIGHT declares in its
    /// docDefaults that the LEFT's (retained) docDefaults lack or value differently must be stated
    /// on the updated style's CURRENT payload, or the accepted view renders with the left's value.
    /// A key the style's own raw payload already carries wins untouched.
    /// </summary>
    private static void MaterializeRightDocDefaults(
        XElement current, XElement? leftDocDefaultsProps, XElement? rightDocDefaultsProps)
    {
        if (rightDocDefaultsProps is null)
            return;
        foreach (var declared in rightDocDefaultsProps.Elements())
        {
            var leftDeclared = leftDocDefaultsProps?.Element(declared.Name);
            if (current.Element(declared.Name) is { } currentDeclared)
            {
                // Spacing attributes inherit one by one: a current spacing that carries only the
                // neutralizers (after=0) still needs the right's line/lineRule stated when the left
                // values them differently.
                if (declared.Name != W.spacing)
                    continue;
                foreach (var a in declared.Attributes())
                    if (currentDeclared.Attribute(a.Name) is null &&
                        (string?)leftDeclared?.Attribute(a.Name) != a.Value)
                        currentDeclared.SetAttributeValue(a.Name, a.Value);
                continue;
            }
            if (leftDeclared is not null && IrHasher.SameMarkup(leftDeclared, declared))
                continue;
            current.Add(StripUnids(new XElement(declared)));
        }
    }

    /// <summary>Replace only the style property slices supplied by a presentation projection, preserving the
    /// style metadata and the schema-required pPr → rPr → table-property ordering.</summary>
    private static void ReplaceStyleProperties(XElement style, XElement? pPr, XElement? rPr)
    {
        if (pPr is not null)
            style.Elements(W.pPr).Remove();
        if (rPr is not null)
            style.Elements(W.rPr).Remove();

        if (pPr is not null)
        {
            var pPrAnchor = style.Elements().FirstOrDefault(e =>
                e.Name == W.rPr || e.Name == W.tblPr || e.Name == W.trPr || e.Name == W.tcPr ||
                e.Name == W.tblStylePr);
            if (pPrAnchor is null)
                style.Add(pPr);
            else
                pPrAnchor.AddBeforeSelf(pPr);
        }

        if (rPr is not null)
        {
            var rPrAnchor = style.Elements().FirstOrDefault(e =>
                e.Name == W.tblPr || e.Name == W.trPr || e.Name == W.tcPr || e.Name == W.tblStylePr);
            if (rPrAnchor is null)
                style.Add(rPr);
            else
                rPrAnchor.AddBeforeSelf(rPr);
        }
    }

    private static void NormalizeStylePropertyOrder(XElement props, string[] order)
    {
        var children = props.Elements().Select((element, index) => new
        {
            Element = element,
            Index = index,
            Rank = element.Name.Namespace == W.w
                ? System.Array.IndexOf(order, element.Name.LocalName)
                : -1,
        }).OrderBy(item => item.Rank >= 0 ? item.Rank : 10_000 + item.Index).ToList();
        foreach (var child in children)
            child.Element.Remove();
        props.Add(children.Select(child => child.Element));
    }

    /// <summary>Raw-equivalent pPr/rPr payloads are not enough to prove a docDefaults-only change: a changed
    /// basedOn edge would also change effective formatting but needs its own semantic style diff. The first
    /// presentation slice requires the cascade edge to be identical on both sides.</summary>
    private static bool StyleCascadeMetadataEqual(XElement leftStyle, XElement rightStyle) =>
        string.Equals((string?)leftStyle.Element(W.basedOn)?.Attribute(W.val),
            (string?)rightStyle.Element(W.basedOn)?.Attribute(W.val), StringComparison.Ordinal);

    private static bool HasStylePropertyRevisions(XElement style) =>
        style.Descendants(W.pPrChange).Any() || style.Descendants(W.rPrChange).Any();

    /// <summary>
    /// Project a copied, right-only paragraph style as Word does for the guarded total-replacement
    /// shape. The body keeps its source pPr/rPr verbatim; only the otherwise unreachable style
    /// definition is made explicit against the LEFT stock defaults, with the raw source payload kept
    /// in tracked property history. That keeps accept/reject content and direct formatting unchanged.
    /// </summary>
    private static void NormalizeInsertedParagraphStyle(
        XElement outputStyle, XElement rightStyle, XElement stockDocDefaults, RenderState state)
    {
        var sourcePPr = RawStylePayload(W.pPr, rightStyle);
        var sourceRPr = RawStylePayload(W.rPr, rightStyle);
        var currentPPr = new XElement(sourcePPr);
        var currentRPr = new XElement(sourceRPr);
        var stockPPr = StockStyleProperties(stockDocDefaults, W.pPr);
        var stockRPr = StockStyleProperties(stockDocDefaults, W.rPr);

        // Word's imported style payloads pin an auto 12pt line even when the right source delegated
        // spacing to its own empty docDefaults. Preserve real before/after values from the source;
        // only supply a zero after-value when it was inherited. This is the layout-critical piece of
        // the malformed pgsz → uiPriority projection.
        EnsureCompactStyleSpacing(currentPPr);
        NormalizeInsertedStyleRunProperties(currentRPr, stockRPr);

        bool isDefaultParagraphStyle = IsOn((string?)rightStyle.Attribute(W._default));
        // For the right default, the old payload is the left package's stock defaults — precisely the
        // values this projection supersedes. Other right-only styles archive their direct source
        // payload; after reject every one is unreachable by the guard, but retaining it makes the
        // change history honest and inspectable.
        var previousPPr = isDefaultParagraphStyle ? stockPPr : sourcePPr;
        var previousRPr = isDefaultParagraphStyle ? stockRPr : sourceRPr;
        if (!XNode.DeepEquals(currentPPr, previousPPr))
            currentPPr.Add(new XElement(W.pPrChange, state.RevisionAttributes(), new XElement(previousPPr)));
        if (!XNode.DeepEquals(currentRPr, previousRPr))
            currentRPr.Add(new XElement(W.rPrChange, state.RevisionAttributes(), new XElement(previousRPr)));

        outputStyle.Elements(W.pPr).Remove();
        outputStyle.Elements(W.rPr).Remove();
        var anchor = outputStyle.Elements().FirstOrDefault(e =>
            e.Name == W.tblPr || e.Name == W.trPr || e.Name == W.tcPr || e.Name == W.tblStylePr);
        if (anchor is null)
        {
            outputStyle.Add(currentPPr);
            outputStyle.Add(currentRPr);
        }
        else
        {
            anchor.AddBeforeSelf(currentPPr);
            anchor.AddBeforeSelf(currentRPr);
        }
    }

    private static XElement StockStyleProperties(XElement docDefaults, XName propertyName)
    {
        var properties = propertyName == W.pPr
            ? docDefaults.Element(W.pPrDefault)?.Element(W.pPr)
            : docDefaults.Element(W.rPrDefault)?.Element(W.rPr);
        return new XElement(propertyName, properties?.Elements());
    }

    /// <summary>Ensure the compact Word-style line spacing without replacing source direct pPr
    /// facts such as heading before/after spacing, outline level, shading, or indentation.</summary>
    private static void EnsureCompactStyleSpacing(XElement pPr)
    {
        var spacing = pPr.Element(W.spacing);
        if (spacing is null)
        {
            spacing = new XElement(W.spacing,
                new XAttribute(W.after, 0),
                new XAttribute(W.line, 240),
                new XAttribute(W.lineRule, "auto"));
            // Insert before the first present CT_PPrBase child ordered after w:spacing (or any
            // foreign-namespace extension, which likewise belongs after the standard sequence). In
            // particular w:ind/w:jc commonly occur without explicit spacing; appending in that
            // shape violates schema order and makes Word repair the styles part on open.
            var tail = pPr.Elements().FirstOrDefault(e =>
                PPrChildrenAfterSpacing.Contains(e.Name) || e.Name.Namespace != W.w);
            if (tail is null)
                pPr.Add(spacing);
            else
                tail.AddBeforeSelf(spacing);
        }
        else
        {
            if (spacing.Attribute(W.after) is null)
                spacing.SetAttributeValue(W.after, 0);
            spacing.SetAttributeValue(W.line, 240);
            spacing.SetAttributeValue(W.lineRule, "auto");
        }

        // Word writes the schema-default color explicitly when it materializes a shaded style.
        // This is rendering-neutral but makes the copied style deterministic across consumers.
        var shading = pPr.Element(W.shd);
        if (shading is not null && shading.Attribute(W.color) is null)
            shading.SetAttributeValue(W.color, "auto");
    }

    /// <summary>
    /// Materialize only the run-format facts that differ from the stock left defaults. A right
    /// 12-point style inherits size from stock, while an explicit larger heading/title keeps its
    /// size. Modern stock has kern=2, whereas Word projects these imported source styles with
    /// kern=0.
    /// </summary>
    private static void NormalizeInsertedStyleRunProperties(XElement rPr, XElement stockRPr)
    {
        var stockSize = (string?)stockRPr.Element(W.sz)?.Attribute(W.val);
        var stockSizeCs = (string?)stockRPr.Element(W.szCs)?.Attribute(W.val);
        var size = rPr.Element(W.sz);
        var sizeCs = rPr.Element(W.szCs);
        if (size is not null && sizeCs is not null &&
            string.Equals((string?)size.Attribute(W.val), stockSize, StringComparison.Ordinal) &&
            string.Equals((string?)sizeCs.Attribute(W.val), stockSizeCs, StringComparison.Ordinal))
        {
            size.Remove();
            sizeCs.Remove();
        }

        // Only override kerning when the stock defaults supplied a nonzero baseline. An explicit
        // source kern setting is direct style formatting and must remain authoritative.
        if (stockRPr.Element(W.kern) is not null && rPr.Element(W.kern) is null)
        {
            var kern = new XElement(W.kern, new XAttribute(W.val, 0));
            // Extensions such as w14:ligatures belong after the standard CT_RPr sequence, so they
            // are an insertion tail too. Appending kern after one is just as schema-invalid as
            // appending it after w:lang.
            var tail = rPr.Elements().FirstOrDefault(e =>
                RPrChildrenAfterKern.Contains(e.Name) || e.Name.Namespace != W.w);
            if (tail is null)
                rPr.Add(kern);
            else
                tail.AddBeforeSelf(kern);
        }

    }

    /// <summary>
    /// Synthesize numbering definitions for body <c>w:numId</c> references that resolve to nothing —
    /// Microsoft Word's own dangling-numId repair (verified against its compare oracle output): a
    /// decimal multilevel abstract (lvlText "%N.", 720-twip-per-level hanging indents) plus a
    /// <c>w:num</c> mapping the dangling id onto it. No-op when every referenced id is defined.
    /// </summary>
    private static void RepairDanglingNumberingReferences(MainDocumentPart main)
    {
        var body = main.GetXDocument().Root?.Element(W.body);
        if (body is null)
            return;
        var referenced = body.Descendants(W.numId)
            .Select(e => (string?)e.Attribute(W.val))
            .Where(v => !string.IsNullOrEmpty(v) && v != "0")
            .Select(v => v!)
            .ToHashSet(StringComparer.Ordinal);
        if (referenced.Count == 0)
            return;

        var numberingPart = main.NumberingDefinitionsPart;
        var defined = numberingPart?.GetXDocument().Root?.Elements(W.num)
            .Select(n => (string?)n.Attribute(W.numId))
            .Where(v => v is not null)
            .Select(v => v!)
            .ToHashSet(StringComparer.Ordinal) ?? new HashSet<string>(StringComparer.Ordinal);
        var dangling = referenced.Except(defined).OrderBy(v => v, StringComparer.Ordinal).ToList();
        if (dangling.Count == 0)
            return;

        numberingPart ??= main.AddDeterministicPart<NumberingDefinitionsPart>("rIdNumbering");
        var numXDoc = numberingPart.GetXDocument();
        if (numXDoc.Root is null)
            numXDoc.Add(new XElement(W.numbering,
                new XAttribute(XNamespace.Xmlns + "w", W.w.NamespaceName)));
        var root = numXDoc.Root!;

        int nextAbstract = root.Elements(W.abstractNum)
            .Select(a => int.TryParse((string?)a.Attribute(W.abstractNumId), out var id) ? id : -1)
            .DefaultIfEmpty(-1)
            .Max() + 1;
        foreach (var id in dangling)
        {
            var abstractNum = new XElement(W.abstractNum,
                new XAttribute(W.abstractNumId, nextAbstract),
                new XElement(W.multiLevelType, new XAttribute(W.val, "multilevel")),
                Enumerable.Range(0, 9).Select(i => new XElement(W.lvl,
                    new XAttribute(W.ilvl, i),
                    new XElement(W.start, new XAttribute(W.val, 1)),
                    new XElement(W.numFmt, new XAttribute(W.val, "decimal")),
                    new XElement(W.lvlText, new XAttribute(W.val, $"%{i + 1}.")),
                    new XElement(W.lvlJc, new XAttribute(W.val, "left")),
                    new XElement(W.pPr,
                        new XElement(W.ind,
                            new XAttribute(W.left, 720 * (i + 1)),
                            new XAttribute(W.hanging, 720))))));
            WordprocessingMLUtil.InsertNumberingChildInOrder(root, abstractNum);
            WordprocessingMLUtil.InsertNumberingChildInOrder(root, new XElement(W.num,
                new XAttribute(W.numId, id),
                new XElement(W.abstractNumId, new XAttribute(W.val, nextAbstract))));
            nextAbstract++;
        }
        numberingPart.PutXDocument();
    }

    /// <summary>Default roles establish correspondence independently of display names. Admit only
    /// unique paragraph definitions and resolvable chains; a cross-type id collision cannot be used
    /// as a paragraph reference in the merged styles part.</summary>
    private static string? ReadChangedDefaultParagraphStyleId(WmlDocument left, WmlDocument right, RenderState state)
    {
        if (state.Settings.PreserveInputRevisions || !state.Settings.TrackParagraphFormatChanges ||
            state.Left.Styles.DefaultParagraphStyleId == state.Right.Styles.DefaultParagraphStyleId)
            return null;
        var rightId = state.Right.Styles.DefaultParagraphStyleId;

        XElement? Styles(WmlDocument document, Uri? partUri)
        {
            if (partUri is null)
                return null;
            using var stream = new MemoryStream(document.DocumentByteArray, writable: false);
            using var zip = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Read);
            using var input = zip.GetEntry(partUri.OriginalString.TrimStart('/'))?.Open();
            return input is null ? null : XDocument.Load(input).Root;
        }
        var leftRoot = Styles(left, state.Left.Styles.PartUri);
        var rightRoot = Styles(right, state.Right.Styles.PartUri);
        if (leftRoot is null || rightRoot is null)
            return null;
        bool DefaultCountIs(XElement root, int expected) => root.Elements(W.style).Count(style =>
            (string?)style.Attribute(W.type) == "paragraph" && IsOn((string?)style.Attribute(W._default))) == expected;
        if (!DefaultCountIs(leftRoot, state.Left.Styles.DefaultParagraphStyleId is null ? 0 : 1) ||
            !DefaultCountIs(rightRoot, rightId is null ? 0 : 1))
            return null;
        var rightStyles = rightRoot.Elements(W.style).Where(style => style.Attribute(W.styleId) is not null)
            .GroupBy(style => (string)style.Attribute(W.styleId)!, StringComparer.Ordinal).ToArray();
        if (rightStyles.Any(group => group.Count() != 1))
            return null;
        if (rightId is null)
        {
            var usedIds = leftRoot.Elements(W.style).Concat(rightRoot.Elements(W.style))
                .Select(style => (string?)style.Attribute(W.styleId)).ToHashSet(StringComparer.Ordinal);
            string id = "DocxodusImplicitParagraph";
            for (int suffix = 1; usedIds.Contains(id); suffix++)
                id = "DocxodusImplicitParagraph" + suffix;
            var (pPr, rPr) = ResolveEffectiveStyleFormatting(rightRoot, "paragraph", id,
                LeftDocDefaultsProps(leftRoot, paragraphAxis: false) ?? new XElement(W.rPr));
            AddDocDefaultsNeutralizers(pPr, LeftDocDefaultsProps(leftRoot, paragraphAxis: true), pPr,
                paragraphAxis: true, LeftDocDefaultsProps(rightRoot, paragraphAxis: true));
            var fonts = rPr.Element(W.rFonts);
            if (fonts is null)
            {
                fonts = new XElement(W.rFonts);
                rPr.AddFirst(fonts);
            }
            foreach (var axis in new[] { W.ascii, W.hAnsi, W.cs })
                if (fonts.Attribute(axis) is null)
                    fonts.SetAttributeValue(axis, "Times New Roman");
            if (rPr.Element(W.sz) is null)
                rPr.Add(new XElement(W.sz, new XAttribute(W.val, "20")));
            if (rPr.Element(W.szCs) is null)
                rPr.Add(new XElement(W.szCs, new XAttribute(W.val, "20")));
            NormalizeStylePropertyOrder(pPr, StylePPrChildOrder);
            NormalizeStylePropertyOrder(rPr, StyleRPrChildOrder);
            state.ImplicitParagraphStyle = new XElement(W.style,
                new XAttribute(W.type, "paragraph"), new XAttribute(W.styleId, id),
                new XElement(W.name, new XAttribute(W.val, "Implicit paragraph formatting")), pPr, rPr);
            return id;
        }
        var stylesById = rightStyles.ToDictionary(group => group.Key, group => group.Single(), StringComparer.Ordinal);
        var chain = new HashSet<string>(StringComparer.Ordinal);
        if (!TryAddRightParagraphStyleChain(rightId, stylesById, chain) || chain.Any(id =>
            leftRoot.Elements(W.style).Any(style => (string?)style.Attribute(W.styleId) == id &&
                (string?)style.Attribute(W.type) != "paragraph")))
            return null;
        return rightId;
    }

    private static void BindChangedDefaultParagraphStyle(XElement paragraph, RenderState state)
    {
        if (state.ChangedDefaultParagraphStyleId is not { } id || paragraph.Name != W.p)
            return;
        var pPr = paragraph.Element(W.pPr);
        if (pPr?.Element(W.pStyle) is not null)
            return;
        if (pPr is null)
        {
            pPr = new XElement(W.pPr);
            paragraph.AddFirst(pPr);
        }
        pPr.AddFirst(new XElement(W.pStyle, new XAttribute(W.val, id)));
    }

    /// <summary>Drop a paragraph style only if neither document defines it.</summary>
    private static void DropUnresolvableStyleRef(XElement pPr, RenderState state)
    {
        var pStyle = pPr.Element(W.pStyle);
        if (pStyle is not null && (string?)pStyle.Attribute(W.val) is { } id && !state.PairedParagraphStyleResolves(id))
            pStyle.Remove();
    }

    /// <summary>
    /// Remove paragraph-style references in the rendered main body that cannot resolve against the
    /// FINAL paragraph-style registry. This closes the verbatim EqualBlock and archived
    /// <c>w:pPrChange</c> paths, which have no paired-paragraph context in which to invoke
    /// <see cref="DropUnresolvableStyleRef"/>. Restricting the lookup to paragraph styles is
    /// intentional: a matching character/table style does not make a <c>w:pStyle</c> valid.
    /// </summary>
    private static void DropDanglingParagraphStyleRefs(MainDocumentPart main)
    {
        var body = main.GetXDocument().Root?.Element(W.body);
        if (body is null)
            return;

        var knownParagraphStyles = main.StyleDefinitionsPart?.GetXDocument().Root?
            .Elements(W.style)
            .Where(style => (string?)style.Attribute(W.type) == "paragraph")
            .Select(style => (string?)style.Attribute(W.styleId))
            .Where(id => !string.IsNullOrEmpty(id))
            .Select(id => id!)
            .ToHashSet(StringComparer.Ordinal) ?? new HashSet<string>(StringComparer.Ordinal);

        var dangling = body.Descendants(W.pStyle)
            .Where(pStyle => (string?)pStyle.Attribute(W.val) is not { } id ||
                !knownParagraphStyles.Contains(id))
            .ToList();
        if (dangling.Count == 0)
            return;

        foreach (var pStyle in dangling)
            pStyle.Remove();
        main.PutXDocument();
    }

    /// <summary>
    /// Rebind live RIGHT-sourced paragraph numbering to definitions that collision handling imported under a
    /// fresh id.  An equal paragraph can still be semantically changed when its shared <c>w:numId</c> resolves
    /// through a different numbering definition, so its current properties take the imported id and its left
    /// properties are preserved in <c>w:pPrChange</c>.  Accept therefore resolves the right definition and
    /// reject restores the left definition.  Deleted/move-from paragraphs and archived <c>*Change</c> payloads
    /// remain left-sourced.  Covers the main document, headers, footers, footnotes, and endnotes.
    /// </summary>
    internal static void RebindRightNumberingReferences(
        MainDocumentPart main, Dictionary<int, int> numIdMap, RenderState state, Func<XElement, int?>? inheritedList = null)
    {
        if (numIdMap.Count == 0)
            return;
        var parts = new List<OpenXmlPart> { main };
        parts.AddRange(main.HeaderParts);
        parts.AddRange(main.FooterParts);
        if (main.FootnotesPart is not null)
            parts.Add(main.FootnotesPart);
        if (main.EndnotesPart is not null)
            parts.Add(main.EndnotesPart);
        foreach (var part in parts)
        {
            var xDoc = part.GetXDocument();
            var changed = false;
            foreach (var paragraph in xDoc.Descendants(W.p).ToList())
            {
                if (IsDeletedParagraph(paragraph))
                    continue;
                var pPr = paragraph.Element(W.pPr);
                var numIdEl = pPr?.Element(W.numPr)?.Element(W.numId);
                var effective = numIdEl is null ? inheritedList?.Invoke(paragraph)
                    : int.TryParse((string?)numIdEl.Attribute(W.val), out var direct) ? direct : (int?)null;
                if (effective is not int id || !numIdMap.TryGetValue(id, out var mapped))
                    continue;

                if (pPr is null)
                    paragraph.AddFirst(pPr = new XElement(W.pPr));
                XElement? oldPPr = null;
                if (state.Settings.TrackParagraphFormatChanges &&
                    !IsInsertedParagraph(paragraph) &&
                    pPr!.Element(W.pPrChange) is null)
                {
                    oldPPr = StripUnids(new XElement(W.pPr, pPr.Attributes(),
                        pPr.Elements().Where(e => e.Name != W.rPr && e.Name != W.sectPr && e.Name != W.pPrChange)));
                    // The live numPr may carry the comparison's numberingChange. The archived pPr is the
                    // pre-rebind property payload, not another revision container; copying that marker here
                    // would duplicate its w:id between the live and archived numPr and violate OOXML's
                    // document-wide revision-id uniqueness constraint.
                    oldPPr.Descendants(W.numberingChange).Remove();
                }

                if (numIdEl is null)
                {
                    var numPr = pPr.Element(W.numPr);
                    if (numPr is null)
                        pPr.Add(numPr = new XElement(W.numPr));
                    numPr.Add(numIdEl = new XElement(W.numId));
                }
                numIdEl.SetAttributeValue(W.val, mapped);
                if (oldPPr is not null)
                    pPr!.Add(new XElement(W.pPrChange, state.RevisionAttributes(), oldPPr));
                changed = true;
            }
            if (changed)
                part.PutXDocument();
        }
    }

    /// <summary>
    /// Harvest list-identity evidence for the numbering import: every (right numId, left numId)
    /// pair carried by a paragraph pair the diff aligned as present on BOTH sides — equal,
    /// format-only, modified, moved, or a split/merge member, including paragraphs inside aligned
    /// table rows/cells and the note/header/footer scopes. A new instance of an aligned
    /// definition with no restart continues that list's count (#1974). Other new lists
    /// get independent definitions even when their formatting happens to match.
    /// </summary>
    private static IReadOnlyCollection<(int FromNumId, int ToNumId)> CollectAlignedNumIdPairs(
        IrEditScript script, RenderState state) =>
        CollectAlignedNumIdPairs(state.Left, state.Right, script.Operations,
            (script.NoteOps?.Select(n => n.Ops) ?? []).Concat(script.HeaderFooterOps?.Select(s => s.Ops) ?? []));

    /// <summary>The (right numId, left numId) pairs of the paragraphs <paramref name="operations"/> and each list
    /// of <paramref name="scopeOperations"/> align between <paramref name="leftDocument"/> and
    /// <paramref name="rightDocument"/>, as <see cref="CollectAlignedNumIdPairs(IrEditScript, RenderState)"/> describes:
    /// also one reviewer's comparison with the base in a consolidate (issue #1949).</summary>
    internal static IReadOnlyCollection<(int FromNumId, int ToNumId)> CollectAlignedNumIdPairs(
        IrDocument leftDocument, IrDocument rightDocument, IEnumerable<IrEditOp> operations,
        IEnumerable<IEnumerable<IrEditOp>> scopeOperations)
    {
        var pairs = new HashSet<(int FromNumId, int ToNumId)>();

        void AddBlockPair(IrBlock? left, IrBlock? right)
        {
            if (left is IrParagraph leftPara && right is IrParagraph rightPara)
            {
                var leftNumId = leftPara.List?.NumId ?? leftPara.Format.NumId;
                var rightNumId = rightPara.List?.NumId ?? rightPara.Format.NumId;
                if (leftNumId is int toNumId && rightNumId is int fromNumId)
                    pairs.Add((fromNumId, toNumId));
            }
            else if (left is IrTable leftTable && right is IrTable rightTable)
            {
                // Only content-aligned table pairs reach this path (equal/format-only, or an
                // equal row resolved below), so the grids correspond positionally.
                foreach (var (leftRow, rightRow) in leftTable.Rows.Zip(rightTable.Rows))
                    AddRowPair(leftRow, rightRow);
            }
            else if (left is IrSdtBlock leftSdt && right is IrSdtBlock rightSdt && IrSdtBlock.SameShell(leftSdt, rightSdt) &&
                leftSdt.Blocks.Count == rightSdt.Blocks.Count)
            {
                // A content control reaches here aligned whole (equal, format-only or moved): one the diff changed
                // in place has its own ops. Its blocks then correspond in order, as a list inside it does (issue #1949).
                foreach (var (leftBlock, rightBlock) in leftSdt.Blocks.Zip(rightSdt.Blocks))
                    AddBlockPair(leftBlock, rightBlock);
            }
        }

        void AddRowPair(IrRow leftRow, IrRow rightRow)
        {
            foreach (var (leftCell, rightCell) in leftRow.Cells.Zip(rightRow.Cells))
                foreach (var (leftBlock, rightBlock) in leftCell.Blocks.Zip(rightCell.Blocks))
                    AddBlockPair(leftBlock, rightBlock);
        }

        void AddAnchorPair(string? leftAnchor, string? rightAnchor)
        {
            if (leftAnchor is null || rightAnchor is null)
                return;
            leftDocument.AnchorIndex.TryGetValue(leftAnchor, out var leftBlock);
            rightDocument.AnchorIndex.TryGetValue(rightAnchor, out var rightBlock);
            AddBlockPair(leftBlock, rightBlock);
        }

        Dictionary<string, IrRow> RowsByAnchor(IrDocument doc, string? tableAnchor)
        {
            var rows = new Dictionary<string, IrRow>(StringComparer.Ordinal);
            if (tableAnchor is not null &&
                doc.AnchorIndex.TryGetValue(tableAnchor, out var block) && block is IrTable table)
                foreach (var row in table.Rows)
                    rows[row.Anchor.ToString()] = row;
            return rows;
        }

        void WalkTableDiff(IrTableDiff tableDiff, string? leftTableAnchor, string? rightTableAnchor)
        {
            // Row anchors are not block anchors (no AnchorIndex entry); resolve them inside the
            // two table pair members. Moved rows pair by group id, like blocks.
            var leftRows = RowsByAnchor(leftDocument, leftTableAnchor);
            var rightRows = RowsByAnchor(rightDocument, rightTableAnchor);
            var movedSources = new Dictionary<int, string>();
            var movedDests = new Dictionary<int, string>();
            void AddRowAnchorPair(string? leftAnchor, string? rightAnchor)
            {
                if (leftAnchor is not null && rightAnchor is not null &&
                    leftRows.TryGetValue(leftAnchor, out var leftRow) &&
                    rightRows.TryGetValue(rightAnchor, out var rightRow))
                    AddRowPair(leftRow, rightRow);
            }
            foreach (var rowOp in tableDiff.RowOps)
            {
                switch (rowOp.Kind)
                {
                    case IrRowOpKind.EqualRow:
                        AddRowAnchorPair(rowOp.LeftRowAnchor, rowOp.RightRowAnchor);
                        break;
                    case IrRowOpKind.ModifyRow:
                        if (rowOp.CellOps is { } cellOps)
                            foreach (var cellOp in cellOps)
                                if (cellOp.BlockOps is { } blockOps)
                                    WalkOps(blockOps);
                        break;
                    case IrRowOpKind.MovedRow when rowOp.MoveGroupId is int groupId:
                        if (rowOp.IsMoveSource == true && rowOp.LeftRowAnchor is { } source)
                            movedSources[groupId] = source;
                        else if (rowOp.IsMoveSource == false && rowOp.RightRowAnchor is { } dest)
                            movedDests[groupId] = dest;
                        break;
                }
            }
            foreach (var (groupId, source) in movedSources)
                if (movedDests.TryGetValue(groupId, out var dest))
                    AddRowAnchorPair(source, dest);
        }

        void WalkOps(IEnumerable<IrEditOp> ops)
        {
            // An aligner move never leaves its op list, so source/destination joining stays per list (ids are
            // unique across the script since issue #924). Relocations across lists are not joined here.
            var moveSources = new Dictionary<int, string>();
            var moveDests = new Dictionary<int, string>();
            foreach (var op in ops)
            {
                switch (op.Kind)
                {
                    case IrEditOpKind.EqualBlock:
                    case IrEditOpKind.FormatOnlyBlock:
                        AddAnchorPair(op.LeftAnchor, op.RightAnchor);
                        break;
                    case IrEditOpKind.ModifyBlock:
                        // A modified table's rows may have shifted — pair through the row diff,
                        // never positionally.
                        if (op.TableDiff is { } tableDiff)
                            WalkTableDiff(tableDiff, op.LeftAnchor, op.RightAnchor);
                        else if (op.TokenDiff is not null)
                            AddAnchorPair(op.LeftAnchor, op.RightAnchor);
                        if (op.TextboxDiffs is { } textboxDiffs)
                            foreach (var textboxDiff in textboxDiffs)
                                WalkOps(textboxDiff.Ops);
                        if (op.WrapperOps is { } wrapperOps)
                            WalkOps(wrapperOps);
                        break;
                    case IrEditOpKind.MoveBlock:
                    case IrEditOpKind.MoveModifyBlock:
                        if (op.MoveGroupId is int groupId)
                        {
                            if (op.IsMoveSource == true && op.LeftAnchor is { } source)
                                moveSources[groupId] = source;
                            else if (op.IsMoveSource == false && op.RightAnchor is { } dest)
                                moveDests[groupId] = dest;
                        }
                        break;
                    case IrEditOpKind.SplitBlock:
                        if (op.SplitMergeAnchors is { } rightAnchors)
                            foreach (var rightAnchor in rightAnchors)
                                AddAnchorPair(op.LeftAnchor, rightAnchor);
                        break;
                    case IrEditOpKind.MergeBlock:
                        if (op.SplitMergeAnchors is { } leftAnchors)
                            foreach (var leftAnchor in leftAnchors)
                                AddAnchorPair(leftAnchor, op.RightAnchor);
                        break;
                    case IrEditOpKind.CrossParagraphRunBlock:
                        // Every two-sided cell is evidence its left/right paragraphs are one surviving
                        // block (the fused word-matched pair) — same list-identity semantics as Modify.
                        if (op.CrossParagraphCells is { } crossCells)
                            foreach (var cell in crossCells)
                                AddAnchorPair(cell.LeftAnchor, cell.RightAnchor);
                        break;
                }
            }
            foreach (var (groupId, source) in moveSources)
                if (moveDests.TryGetValue(groupId, out var dest))
                    AddAnchorPair(source, dest);
        }

        WalkOps(operations);
        foreach (var scope in scopeOperations)
            WalkOps(scope);
        return pairs;
    }

    /// <summary>
    /// The RIGHT-side numIds surviving output content can actually reference: every
    /// <c>w:numPr/w:numId</c> in the right package's story parts (the output emits right XML for
    /// all equal/inserted/modified content, so any such reference survives), plus the numbering
    /// references owned by right styles the output imports. Instances outside this set are
    /// definitions nothing renders through — the numbering copy gives THEM the legacy content-dedup
    /// treatment instead of a fresh forked abstractNum (see
    /// <see cref="PackageMerge.CopyMissingNumberingFromOneDocToAnother"/>).
    /// </summary>
    private static IReadOnlySet<int> CollectRightNumberingUsage(
        MainDocumentPart? rightMain, IReadOnlySet<StyleIdentity> rightImportedStyles)
    {
        var used = new HashSet<int>();
        if (rightMain is null)
            return used;

        var parts = new List<OpenXmlPart> { rightMain };
        parts.AddRange(rightMain.HeaderParts);
        parts.AddRange(rightMain.FooterParts);
        if (rightMain.FootnotesPart is not null)
            parts.Add(rightMain.FootnotesPart);
        if (rightMain.EndnotesPart is not null)
            parts.Add(rightMain.EndnotesPart);
        foreach (var part in parts)
        {
            var root = part.GetXDocument().Root;
            if (root is null)
                continue;
            foreach (var numIdEl in root.Descendants(W.numPr).Select(numPr => numPr.Element(W.numId)))
                if (numIdEl is not null && int.TryParse((string?)numIdEl.Attribute(W.val), out var id))
                    used.Add(id);
        }

        // Style-owned list membership counts only for styles the output imports from the right —
        // pre-existing LEFT styles keep resolving through the LEFT numbering definitions.
        var stylesRoot = rightMain.StyleDefinitionsPart?.GetXDocument().Root;
        if (stylesRoot is not null)
            foreach (var style in stylesRoot.Elements(W.style))
            {
                var type = StyleIdCollisions.TypeOf(style);
                var styleId = (string?)style.Attribute(W.styleId);
                if (styleId is null || !rightImportedStyles.Contains(new StyleIdentity(type, styleId)))
                    continue;
                foreach (var numIdEl in style.Descendants(W.numPr).Select(numPr => numPr.Element(W.numId)))
                    if (numIdEl is not null && int.TryParse((string?)numIdEl.Attribute(W.val), out var id))
                        used.Add(id);
            }
        return used;
    }

    /// <summary>
    /// Rebind numbering references owned by styles copied from the RIGHT package.  This deliberately
    /// receives the import-provenance set from <see cref="TrackStyleDefinitionChanges"/> instead of
    /// walking every output style: pre-existing LEFT styles, including archived property histories,
    /// must keep resolving through the LEFT numbering definitions.  Property-change archives within
    /// a copied style are likewise left untouched.
    /// </summary>
    private static void RebindRightImportedStyleNumberingReferences(
        StyleDefinitionsPart? stylesPart, IReadOnlySet<StyleIdentity> rightImportedStyles,
        Dictionary<int, int> numIdMap)
    {
        if (stylesPart is null || rightImportedStyles.Count == 0 || numIdMap.Count == 0)
            return;

        var root = stylesPart.GetXDocument().Root;
        if (root is null)
            return;

        var changed = false;
        foreach (var style in root.Elements(W.style))
        {
            var type = StyleIdCollisions.TypeOf(style);
            var styleId = (string?)style.Attribute(W.styleId);
            if (styleId is null || !rightImportedStyles.Contains(new StyleIdentity(type, styleId)))
                continue;

            // A style can carry paragraph properties directly or in a table-style conditional
            // payload.  Rebind either current payload, but never an archived *Change payload.
            foreach (var numIdEl in style.Descendants(W.numPr).Elements(W.numId).ToList())
            {
                if (numIdEl.Ancestors().Any(a =>
                        a.Name.LocalName.EndsWith("Change", StringComparison.Ordinal)))
                    continue;
                if (int.TryParse((string?)numIdEl.Attribute(W.val), out var id) &&
                    numIdMap.TryGetValue(id, out var mapped))
                {
                    numIdEl.SetAttributeValue(W.val, mapped);
                    changed = true;
                }
            }
        }

        if (changed)
            stylesPart.PutXDocument();
    }

    /// <summary>A paragraph that exists only in the right document: inserted pilcrow
    /// (<c>pPr/rPr/w:ins</c>), or all of its content inside <c>w:ins</c>/<c>w:moveTo</c> wrappers
    /// with no live or deleted runs.</summary>
    private static bool IsInsertedParagraph(XElement paragraph)
    {
        if (paragraph.Element(W.pPr)?.Element(W.rPr)?.Element(W.ins) is not null)
            return true;
        var hasIns = false;
        foreach (var child in paragraph.Elements())
        {
            if (child.Name == W.ins || child.Name == W.moveTo)
                hasIns = true;
            else if (child.Name == W.r || child.Name == W.hyperlink || child.Name == W.del || child.Name == W.moveFrom)
                return false;
        }
        return hasIns;
    }

    /// <summary>A paragraph whose mark is deleted (including a move-from encoded as a deleted mark) belongs to
    /// the left/reject state and must continue resolving through the left numbering definition.</summary>
    private static bool IsDeletedParagraph(XElement paragraph) =>
        paragraph.Element(W.pPr)?.Element(W.rPr)?.Elements().Any(e =>
            e.Name == W.del || e.Name == W.moveFrom) == true;

    /// <summary>When the LEFT package has no styles part, copy the RIGHT's style definitions
    /// (everything but <c>w:docDefaults</c>, which stays with the stock backfill) into a fresh
    /// styles part. See the call site for the decoded provenance. No-op when the left has any
    /// styles part or the right has none.</summary>
    private static void AdoptRightStyleDefinitionsForStylelessLeft(
        MainDocumentPart main, MainDocumentPart? rightMain)
    {
        if (main.StyleDefinitionsPart is not null)
            return;
        var rightRoot = rightMain?.StyleDefinitionsPart?.GetXDocument().Root;
        if (rightRoot is null)
            return;

        var adopted = new XElement(rightRoot);
        adopted.Elements(W.docDefaults).Remove();
        foreach (var attr in adopted.DescendantsAndSelf().Attributes()
                     .Where(a => a.Name.Namespace == PtOpenXml.pt).ToList())
            attr.Remove();

        var stylesPart = main.AddDeterministicPart<StyleDefinitionsPart>("rIdStylesBackfill");
        var stylesDoc = stylesPart.GetXDocument();
        stylesDoc.Add(adopted);
        stylesPart.PutXDocument();
    }

    /// <summary>When the output styles part lacks <c>w:docDefaults</c> (or the whole part is
    /// missing), insert Word's stock docDefaults (<see cref="WordStockDocDefaults"/>) — the era
    /// variant keyed on whether the left shipped a theme. See the call site for provenance.</summary>
    private static void BackfillStockDocDefaults(MainDocumentPart main, bool leftHadTheme)
    {
        var stylesPart = main.StyleDefinitionsPart;
        if (stylesPart is null)
        {
            stylesPart = main.AddDeterministicPart<StyleDefinitionsPart>("rIdStylesBackfill");
            var stylesDoc = stylesPart.GetXDocument();
            stylesDoc.Add(new XElement(W.styles,
                new XAttribute(XNamespace.Xmlns + "w", W.w.NamespaceName)));
            stylesPart.PutXDocument();
        }
        var root = stylesPart.GetXDocument().Root;
        if (root is null || root.Element(W.docDefaults) is not null)
            return;
        var stock = XElement.Parse(leftHadTheme ? WordStockDocDefaults.ClassicXml : WordStockDocDefaults.ModernXml);
        root.AddFirst(stock);
        stylesPart.PutXDocument();
    }

    /// <summary>Write Microsoft Word's stock default theme (<see cref="WordStockTheme"/> — Aptos
    /// fonts, 2023+ Office palette, byte-for-byte as Word's compare backfills it) into a fresh
    /// <see cref="ThemePart"/>. See the call site for why the RIGHT's theme must not be adopted
    /// instead.</summary>
    private static void BackfillDefaultTheme(MainDocumentPart main)
    {
        var themePart = main.AddDeterministicPart<ThemePart>("rIdThemeBackfill");
        using var writer = new StreamWriter(themePart.GetStream(FileMode.Create), new System.Text.UTF8Encoding(false));
        writer.Write(WordStockTheme.Xml);
    }

    /// <summary>The RAW formatting payload of a style definition: its direct <c>pPr</c>/<c>rPr</c>
    /// minus tracked-change markers, rsid noise and the indentation between elements (issue #1939). It is written to the
    /// output as well as compared, so how its XML is written otherwise stays as the source wrote it.</summary>
    private static XElement RawStylePayload(XName name, XElement style)
    {
        var props = style.Element(name);
        var clone = props is null ? new XElement(name) : new XElement(props);
        IrHasher.RemoveInsignificantWhitespace(clone);
        clone.Descendants().Where(d => d.Name == W.rsid || d.Name == W.pPrChange || d.Name == W.rPrChange)
            .Remove();
        clone.DescendantsAndSelf().Attributes().Where(at => at.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal))
            .Remove();
        return clone;
    }

    /// <summary>Compare raw style formatting while deliberately ignoring property-history and rsid noise.
    /// A raw match usually needs no style revision; the separate, tightly guarded docDefaults projection
    /// may still materialize a reversible effective-format delta for a used style.</summary>
    private static bool StyleDefinitionPayloadsEqual(XElement a, XElement b)
        => IrHasher.SameMarkup(RawStylePayload(W.pPr, a), RawStylePayload(W.pPr, b)) &&
           IrHasher.SameMarkup(RawStylePayload(W.rPr, a), RawStylePayload(W.rPr, b));

    /// <summary>
    /// Resolve a style's EFFECTIVE direct formatting within one styles part: docDefaults underlaid,
    /// then the basedOn chain overlaid outermost-first, then the style's own definition. Same-named
    /// property elements replace; <c>w:rFonts</c> merges attribute-wise (matching how Word materializes
    /// the resolved fonts into a tracked style update). Tracked-change and rsid noise excluded.
    /// </summary>
    private static (XElement PPr, XElement RPr) ResolveEffectiveStyleFormatting(
        XElement stylesRoot, string? type, string styleId, XElement? toggleBaseline = null)
    {
        var accPPr = new XElement(W.pPr,
            WordStockDocDefaults.ParagraphProperties(stylesRoot)?.Elements());
        var accRPr = new XElement(W.rPr,
            stylesRoot.Element(W.docDefaults)?.Element(W.rPrDefault)?.Element(W.rPr)?.Elements());

        var chain = new List<XElement>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var currentId = styleId;
        while (currentId is not null && seen.Add(currentId))
        {
            var style = StyleIdCollisions.FindStyle(stylesRoot, type, currentId);
            if (style is null)
                break;
            chain.Add(style);
            currentId = (string?)style.Element(W.basedOn)?.Attribute(W.val);
        }
        chain.Reverse();   // outermost ancestor first, the style itself last

        foreach (var style in chain)
        {
            OverlayProps(accPPr, style.Element(W.pPr));
            OverlayProps(accRPr, style.Element(W.rPr));
        }
        if (toggleBaseline is not null)
        {
            // A root style contributes toggles relative to the retained docDefaults, not absolute
            // boolean values. Compose each source chain by XOR, then express its result against
            // that common baseline. This avoids applying inherited bold/italic a second time.
            var sourceDefaults = LeftDocDefaultsProps(stylesRoot, paragraphAxis: false);
            foreach (var name in StyleToggleNames)
            {
                bool toggle = StyleToggleOn(sourceDefaults?.Element(name)) ^ StyleToggleOn(toggleBaseline.Element(name));
                foreach (var style in chain)
                    toggle ^= StyleToggleOn(style.Element(W.rPr)?.Element(name));
                accRPr.Elements(name).Remove();
                if (toggle)
                    accRPr.Add(new XElement(name));
            }
        }
        StripStyleNoise(accPPr);
        StripStyleNoise(accRPr);
        return (accPPr, accRPr);
    }

    private static readonly XName[] StyleToggleNames =
    {
        W.b, W.bCs, W.caps, W.emboss, W.i, W.iCs, W.imprint, W.outline, W.shadow,
        W.smallCaps, W.strike, W.vanish,
    };

    private static bool StyleToggleOn(XElement? element) => element is not null &&
        WordprocessingMLUtil.OnOffValue((string?)element.Attribute(W.val)) != false;

    /// <summary>The rFonts slot pairs: a concrete attribute and the theme reference that OUTRANKS it
    /// in the same slot. A layer declaring one member of a pair overrides the other from below.</summary>
    private static readonly (XName Concrete, XName Theme)[] RFontsSlots =
    {
        (W.ascii, W.asciiTheme), (W.hAnsi, W.hAnsiTheme), (W.eastAsia, W.eastAsiaTheme), (W.cs, W.cstheme),
    };

    private static void OverlayProps(XElement acc, XElement? layer)
    {
        if (layer is null)
            return;
        foreach (var prop in layer.Elements())
        {
            if (prop.Name == W.pPrChange || prop.Name == W.rPrChange || prop.Name == W.rsid)
                continue;
            var existing = acc.Element(prop.Name);
            if ((prop.Name == W.rFonts || prop.Name == W.spacing || prop.Name == W.ind) && existing is not null)
            {
                // Spacing and indentation inherit attribute by attribute. Fonts also merge per
                // SLOT: a theme attribute outranks the concrete one in
                // the same slot, so a layer that declares either member must clear the other from the
                // accumulated element — materializing ascii="Times New Roman" while a lower layer's
                // asciiTheme rides along would still render the theme font.
                foreach (var (concrete, theme) in RFontsSlots)
                {
                    if (prop.Attribute(concrete) is not null)
                        existing.Attribute(theme)?.Remove();
                    if (prop.Attribute(theme) is not null)
                        existing.Attribute(concrete)?.Remove();
                }
                foreach (var at in prop.Attributes())
                    existing.SetAttributeValue(at.Name, at.Value);
                continue;
            }
            existing?.Remove();
            acc.Add(new XElement(prop));
        }
    }

    private static void StripStyleNoise(XElement props)
    {
        props.Descendants().Where(d => d.Name == W.rsid).Remove();
        props.DescendantsAndSelf().Attributes()
            .Where(at => at.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal)).Remove();
    }

    /// <summary>
    /// Reconcile every <c>w:headerReference</c>/<c>w:footerReference</c> in the output body (see the
    /// call site in <see cref="Render"/> for the phenomenon): a reference whose <c>r:id</c> does not
    /// resolve to a part of its own kind is REBOUND to the output part carrying that story — the part
    /// the story diff produced for the right part with that id (matched → merged left part; inserted →
    /// fresh part), or a wholesale import of the right story part as a last resort — and only
    /// references neither package can resolve are removed. Finally, duplicate same-kind/same-type
    /// references within one sectPr (a rebind can land next to a story-diff-attached reference to the
    /// SAME part) are collapsed to the first.
    /// </summary>
    private static void RebindOrStripStoryReferences(
        RenderState state, MainDocumentPart main, MainDocumentPart? rightMain)
    {
        var xDoc = main.GetXDocument();
        var body = xDoc.Root?.Element(W.body);
        if (body is null)
            return;

        var headerIds = new HashSet<string>(StringComparer.Ordinal);
        var footerIds = new HashSet<string>(StringComparer.Ordinal);
        foreach (var rel in main.Parts)
        {
            if (rel.OpenXmlPart is HeaderPart)
                headerIds.Add(rel.RelationshipId);
            else if (rel.OpenXmlPart is FooterPart)
                footerIds.Add(rel.RelationshipId);
        }

        var remap = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var el in body.Descendants()
                     .Where(e => e.Name == W.headerReference || e.Name == W.footerReference)
                     .ToList())
        {
            var isHeader = el.Name == W.headerReference;
            var valid = isHeader ? headerIds : footerIds;
            if ((string?)el.Attribute(R.id) is not { Length: > 0 } id)
            {
                el.Remove();
                continue;
            }
            if (valid.Contains(id))
                continue;
            if (remap.TryGetValue(id, out var mappedId))
            {
                el.SetAttributeValue(R.id, mappedId);
                continue;
            }

            OpenXmlPart? rightPart = null;
            if (rightMain is not null)
            {
                try { rightPart = rightMain.GetPartById(id); }
                catch (ArgumentOutOfRangeException) { }
            }
            var kindMatches = isHeader ? rightPart is HeaderPart : rightPart is FooterPart;
            if (!kindMatches || rightPart is null)
            {
                el.Remove();   // unresolvable in either package — inheritance takes over
                continue;
            }

            if (!state.StoryOutputParts.TryGetValue(rightPart.Uri, out var target))
            {
                // Last resort: import the right story part wholesale. Descendants carrying their own
                // relationship references (drawings, embedded images) are pruned — their relationship
                // graph did not come along, and a dangling id INSIDE the story part would make the
                // package unloadable again. Text, fields and page numbers survive.
                target = isHeader
                    ? main.AddDeterministicPart<HeaderPart>("rIdHeader")
                    : (OpenXmlPart)main.AddDeterministicPart<FooterPart>("rIdFooter");
                var clone = new XElement(rightPart.GetXDocument().Root!);
                clone.Descendants()
                    .Where(d => d.Attributes().Any(a => a.Name.Namespace == R.r))
                    .ToList()
                    .ForEach(d => d.Remove());
                foreach (var attr in clone.DescendantsAndSelf().Attributes()
                             .Where(a => a.Name.Namespace == PtOpenXml.pt).ToList())
                    attr.Remove();
                var targetXDoc = target.GetXDocument();
                if (targetXDoc.Root is null)
                    targetXDoc.Add(clone);
                else
                    targetXDoc.Root.ReplaceWith(clone);
                target.PutXDocument();
                state.StoryOutputParts[rightPart.Uri] = target;
            }

            var newId = main.GetIdOfPart(target);
            remap[id] = newId;
            el.SetAttributeValue(R.id, newId);
            (isHeader ? headerIds : footerIds).Add(newId);
        }

        // Collapse duplicate same-kind/same-type references within each sectPr (keep the first).
        foreach (var sectPr in body.Descendants(W.sectPr))
        {
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (var el in sectPr.Elements()
                         .Where(e => e.Name == W.headerReference || e.Name == W.footerReference)
                         .ToList())
            {
                var key = $"{el.Name.LocalName}:{(string?)el.Attribute(W.type)}";
                if (!seen.Add(key))
                    el.Remove();
            }
        }
        main.PutXDocument();
    }

    /// <summary>Every relationship id currently in use on <paramref name="part"/>, all kinds
    /// (part, hyperlink, external, data-part reference).</summary>
    private static HashSet<string> UsedRelationshipIds(OpenXmlPart part) =>
        DeterministicPartIds.UsedRelationshipIds(part);

    /// <summary>A relationship id not currently in use by any of the left main part's relationships (parts,
    /// hyperlinks, external links, and data-part references alike). Deterministic: the first free
    /// <c>rIdRemap{n}</c> (n ascending from 1). The dedicated <c>rIdRemap</c> prefix avoids colliding with the
    /// document's own <c>rId{n}</c> numbering — the very collision this remap exists to resolve.</summary>
    private static string FreshRelationshipId(OpenXmlPart leftMain)
    {
        var used = UsedRelationshipIds(leftMain);
        int n = 1;
        string candidate;
        do { candidate = "rIdRemap" + n++; } while (used.Contains(candidate));
        return candidate;
    }

    /// <summary>Rewrite every <c>@r:id</c> (any relationship-namespace attribute) on the right clones that
    /// currently reads <paramref name="oldId"/> to <paramref name="newId"/>, so the remapped relationship
    /// resolves. Scoped to the relationship namespace so only true r:id references are touched.</summary>
    private static void RewriteReferenceId(IReadOnlyList<XElement> rightClones, string oldId, string newId)
    {
        foreach (var clone in rightClones)
            foreach (var attr in clone.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == R.r))
                if (string.Equals((string?)attr, oldId, StringComparison.Ordinal))
                    attr.Value = newId;
    }

    /// <summary>True iff this op concerns a standalone section-break block (a `sec:` anchor on either side, or a
    /// resolved <see cref="IrSectionBreak"/>) — the trailing last-section metadata we never emit into the body.</summary>
    private static bool IsSectionBreakOp(IrEditOp op, RenderState state)
    {
        if ((op.RightAnchor?.StartsWith("sec:", StringComparison.Ordinal) ?? false) ||
            (op.LeftAnchor?.StartsWith("sec:", StringComparison.Ordinal) ?? false))
            return true;
        return ResolveBlock(op.RightAnchor, state.RightSource) is IrSectionBreak ||
               ResolveBlock(op.LeftAnchor, state.Left) is IrSectionBreak;
    }

    private static IrBlock? ResolveBlock(string? anchor, IrDocument doc) =>
        anchor != null && doc.AnchorIndex.TryGetValue(anchor, out var b) ? b : null;

    /// <summary>The source <c>w:p</c>/<c>w:tbl</c>/… XElement a block anchor resolves to, or null. Requires the
    /// block was read with <c>RetainSources=true</c> (the renderer's internal read does this).</summary>
    internal static XElement? SourceElement(string? anchor, IrDocument doc) =>
        ResolveBlock(anchor, doc)?.Source.Element;

    // ------------------------------------------- input-revision preservation (PreserveInputRevisions)

    /// <summary>Range-start → matching range-end names among the tracked revision elements. The two
    /// endpoints of one range deliberately share an id; every other tracked-revision element needs a
    /// distinct annotation id.</summary>
    private static readonly IReadOnlyDictionary<XName, XName> PreservedRangeEnds =
        new Dictionary<XName, XName>
        {
            [W.moveFromRangeStart] = W.moveFromRangeEnd,
            [W.moveToRangeStart] = W.moveToRangeEnd,
            [W.customXmlDelRangeStart] = W.customXmlDelRangeEnd,
            [W.customXmlInsRangeStart] = W.customXmlInsRangeEnd,
        };

    /// <summary>Range-end → matching range-start names, materialized once for normalizing preserved clones.</summary>
    private static readonly IReadOnlyDictionary<XName, XName> PreservedRangeStarts =
        PreservedRangeEnds.ToDictionary(p => p.Value, p => p.Key);

    /// <summary>The run-level revision WRAPPERS a preserved (original) block may legitimately contain as
    /// paragraph children. When <c>PreserveInputRevisions</c> is on, <see cref="MarkWholeParagraph"/> leaves
    /// these intact (a deletion in inserted content also gets the outer insertion) — a foreign <c>w:ins</c> stays a single <c>w:ins</c> (its
    /// content is already marked inserted), a foreign <c>w:del</c>/<c>w:moveFrom</c> stays deleted-grade, and
    /// no same-kind wrapper ever nests. Range markers ride through unchanged (they wrap nothing).</summary>
    private static readonly HashSet<XName> PreservedWrapperNames = new()
    {
        W.ins, W.del, W.moveFrom, W.moveTo,
        W.moveFromRangeStart, W.moveFromRangeEnd, W.moveToRangeStart, W.moveToRangeEnd,
    };

    /// <summary>Emit a carried removed table verbatim, once: a Modify that falls back to whole-block
    /// replacement reaches its group a second time.</summary>
    private static void EmitCarriedRemovedTable(XElement table, RenderState state, List<XElement> sink)
    {
        if (!state.EmittedCarriedTables.Add(table))
            return;
        var preserved = NormalizePreservedClone(new XElement(table), state);
        state.RegisterMediaReferences(preserved);
        sink.Add(StripUnids(preserved));
    }

    /// <summary>A pending move both documents carry is kept with both its halves or not at all. When only one can be drawn,
    /// as when the revised document edits the moved text at its new place, rejecting would repeat the text or lose it,
    /// so both halves are drawn as accepted, like a change only one document has.</summary>
    private static void AcceptHalfDrawnMoves(IrEditScript script, RenderState state)
    {
        if (state.LeftPreservedOriginals is not { } originals)
            return;
        // The blocks each move covers. A range can open in one block and close in a later one.
        var halves = new List<(string Move, XName Side, XElement Block)>();
        var open = new Dictionary<(XName Start, string? Id), string>();
        foreach (var block in originals.Values.SelectMany(group => group))
            foreach (var e in block.DescendantsAndSelf())
                if (e.Name == W.moveFromRangeStart || e.Name == W.moveToRangeStart)
                    open[(e.Name, (string?)e.Attribute(W.id))] = (string?)e.Attribute(W.name) ?? "";
                else if (PreservedRangeStarts.TryGetValue(e.Name, out var start))
                    open.Remove((start, (string?)e.Attribute(W.id)));
                else if (e.Name == W.moveFrom || e.Name == W.moveTo)
                    halves.AddRange(open.Where(range => range.Key.Start == e.Name + "RangeStart").Select(range => (range.Value, e.Name, block)));
        if (halves.Count == 0)
            return;

        var drawn = (state.SharedRemovals?.Values.SelectMany(removals => removals) ?? NoMarkers).ToHashSet();
        foreach (var op in script.Operations.Concat(script.NoteOps?.SelectMany(note => note.Ops) ?? Enumerable.Empty<IrEditOp>()))
            if (op.Kind == IrEditOpKind.EqualBlock && SourceElement(op.LeftAnchor, state.Left) is { } left &&
                SourceElement(op.RightAnchor, state.RightSource) is { } right && state.SharedPreservedGroup(left, right) is { } kept)
                drawn.UnionWith(originals[left].TakeLast(kept.Count));

        // A move without one of its sides has it where the originals could not be read, so that side cannot be drawn.
        while (halves.GroupBy(half => half.Move).FirstOrDefault(move => move.Any(half => !drawn.Contains(half.Block)) ||
            move.Select(half => half.Side).Distinct().Count() < 2) is { } move)
        {
            state.AcceptedMoveBlocks.UnionWith(move.Select(half => half.Block));
            drawn.ExceptWith(state.AcceptedMoveBlocks);
            halves.RemoveAll(half => half.Move == move.Key);
        }
    }

    /// <summary>
    /// Normalize a PRESERVED original clone before emission: every tracked-revision element gets a FRESH
    /// <c>w:id</c> from the render's single ascending counter (the input's own ids would collide with this
    /// diff's — validator-flagged duplicates). The two endpoints of an actual range keep one shared fresh
    /// id, while a wrapper/property-change that happens to reuse its input id gets its own id. This repairs
    /// malformed input documents that reuse one id for unrelated revisions. Non-W-namespace extension
    /// attributes on revision elements (e.g. Word 2023's
    /// <c>w16du:dateUtc</c>) are dropped — the preserved facts are author/date/content, and the extension
    /// attrs are undeclared noise to the SDK schema the output is validated against. <c>xml:space</c> is content:
    /// without it Word trims the spaces at the ends of deleted text, and rejecting joins the words (issue #1998).
    /// </summary>
    private static XElement NormalizePreservedClone(XElement clone, RenderState state, bool redrawn = false)
    {
        foreach (var rev in clone.DescendantsAndSelf().Where(e => TrackedRevisionNames.Contains(e.Name)))
        {
            if (rev.Attribute(W.id) is { } id)
            {
                id.Value = PreservedRangeEnds.ContainsKey(rev.Name)
                    ? state.OpenPreservedRange(rev.Name, id.Value)
                    : PreservedRangeStarts.TryGetValue(rev.Name, out var startName)
                        ? state.ClosePreservedRange(startName, id.Value)
                        : state.PreserveOrRenumberId(id.Value);
                if (!redrawn)
                    state.KeptRevisionIds.Add(id.Value);
            }
            rev.Attributes()
                .Where(a => !a.IsNamespaceDeclaration && a.Name.Namespace != W.w && a.Name.Namespace != XNamespace.Xml)
                .Remove();
        }
        return clone;
    }

    /// <summary>Project a raw LEFT input insertion onto the comparison's DELETE side. Word does not nest the
    /// old <c>w:ins</c> inside a new deletion; it converts that insertion — including a paragraph/row mark —
    /// to deletion-grade markup in place. This helper is called only for the conservative eligibility slice in
    /// <see cref="RenderState.ProjectableLeftDeletionGroup"/>: groups whose tracked state is exclusively
    /// <c>w:ins</c>. That keeps moves/property revisions on the accepted-view fallback until their distinct
    /// source-history semantics are modeled.</summary>
    private static void ProjectLeftInsertionsAsDeletions(XElement clone)
    {
        foreach (var ins in clone.DescendantsAndSelf(W.ins).ToList())
        {
            ins.Name = W.del;
            RevisionOps.SpellTextAsDeleted(ins);
        }
    }

    /// <summary>Project a raw LEFT whole-block deletion onto the comparison's INSERT side. This is the reverse
    /// of <see cref="ProjectLeftInsertionsAsDeletions"/> and is called only after the direct-body ordinal and
    /// strict pure-deletion checks in <see cref="BuildLeftDeletedInsertionIndex"/>. The original author/date
    /// attributes stay on the native revision wrapper; only its sense and text element names change.</summary>
    private static void ProjectLeftDeletionsAsInsertions(XElement clone)
    {
        foreach (var del in clone.DescendantsAndSelf(W.del).ToList())
            del.Name = W.ins;
        foreach (var delText in clone.DescendantsAndSelf(W.delText).ToList())
            delText.Name = W.t;
    }

    private static IReadOnlyList<IrDiffToken> ParagraphRenderTokens(string? anchor, IrDocument doc, IrDiffSettings settings)
    {
        if (anchor != null && doc.AnchorIndex.TryGetValue(anchor, out var block) && block is IrParagraph p)
            return IrTokenText.PlacementTokens(p, settings);
        return Array.Empty<IrDiffToken>();
    }

    /// <summary>Strip the reader-assigned <c>pt:Unid</c> bookkeeping attributes/elements from a cloned element so
    /// the output carries no engine-internal markup.</summary>
    internal static XElement StripUnids(XElement el)
    {
        foreach (var attr in el.DescendantsAndSelf().Attributes()
                     .Where(a => a.Name.Namespace == PtOpenXml.pt || a.Name == PtOpenXml.Unid).ToList())
            attr.Remove();
        return el;
    }

    private enum RevKind { Ins, Del, MoveFrom, MoveTo }

    /// <summary>The OOXML revision-wrapper element name for a <see cref="RevKind"/>.</summary>
    private static XName RevElementName(RevKind kind) => kind switch
    {
        RevKind.Ins => W.ins,
        RevKind.Del => W.del,
        RevKind.MoveFrom => W.moveFrom,
        RevKind.MoveTo => W.moveTo,
        _ => W.ins,
    };

    /// <summary>True for the "delete-grade" kinds whose <c>w:t</c> must become <c>w:delText</c> (the moved-FROM
    /// content is removed on accept, like a deletion).</summary>
    private static bool IsDeleteGrade(RevKind kind) => kind is RevKind.Del or RevKind.MoveFrom;

    // ----------------------------------------------------------------- per-call state

    /// <summary>
    /// Mutable per-<see cref="Render"/> state: the two IR snapshots (with provenance), settings, the SINGLE
    /// ascending revision-id counter (no static state), and the live RIGHT-sourced clone roots whose media must
    /// be imported into the left package. One instance per call ⇒ concurrent renders never share a counter.
    /// </summary>
    internal sealed class RenderState
    {
        private int _nextId = 1;

        public RenderState(IrDocument left, IrDocument right, IrDiffSettings settings)
        {
            Left = left;
            Right = right;
            RightSource = right;   // two-way: the right source IS the right doc — never reassigned, so behavior is unchanged.
            Settings = settings;
        }

        public IrDocument Left { get; }
        public IrDocument Right { get; }
        public IrDiffSettings Settings { get; }

        /// <summary>True for a Consolidate render. A reviewer's row-move group ids are unique within that
        /// reviewer's script only, so a moved row is drawn as a delete + insert there rather than as a
        /// named move range.</summary>
        public bool IsComposite { get; init; }

        public IrCommentAttachments? CommentAttachments { get; init; }
        public string? AttachmentAuthor { get; init; }

        /// <summary>The document the CURRENTLY-emitting op draws inserted/modified ("right-side") block elements
        /// and token text from. In a two-way render this is always <see cref="Right"/> (set once in the ctor and
        /// never reassigned), so behavior is byte-identical to before this field existed. The composite renderer
        /// switches it per op to the contributing reviewer's IR (or <see cref="Left"/>/base for a base-sourced
        /// equal/delete) so the existing emit helpers can be reused per-reviewer.</summary>
        public IrDocument RightSource { get; set; }

        public HashSet<string>? ProjectedPropertyRevisionIds { get; set; }

        public XElement? ImplicitParagraphStyle { get; set; }

        /// <summary>When non-null, overrides Settings.AuthorForRevisions for emitted revision attributes
        /// (composite multi-author rendering). Null for normal two-way render → behavior unchanged.</summary>
        public string? AuthorOverride { get; set; }

        /// <summary>A revised default paragraph style selected by native pPr revisions when the
        /// two packages assign the default role to different ids. The left default stays authoritative
        /// for deleted content and restored implicit references after rejection.</summary>
        public string? ChangedDefaultParagraphStyleId { get; set; }

        // Compare imports the revised document's styles even when no paragraph is inserted (#1976).
        // Consolidate resolves styles separately as each reviewer's definitions are copied.
        public bool PairedParagraphStyleResolves(string styleId) =>
            IsComposite || styleId == ChangedDefaultParagraphStyleId ||
            Left.Styles.Styles.TryGetValue(styleId, out var left) && left.Type == "paragraph" ||
            Right.Styles.Styles.TryGetValue(styleId, out var right) && right.Type == "paragraph";

        /// <summary>Accepted-working-element → ORIGINAL right body element(s) map for
        /// <c>PreserveInputRevisions</c> (see <see cref="IrPreservedSources"/>).
        /// A working block maps to MULTIPLE originals when the document-level accept merged mark-deleted
        /// paragraphs into it (they ride through and vanish again on accept). Null when preservation is
        /// off, when the original body could not be paired, or in a composite render (Consolidate does
        /// not preserve input revisions in v1) — a null map means zero behavior change.</summary>
        public Dictionary<XElement, List<XElement>>? PreservedOriginals { get; set; }
        internal IReadOnlySet<string>? PreservedReplacements { get; set; }

        /// <summary>The base document's bookmark names, for <see cref="CarryReviewerOnlyBookmarks"/>.</summary>
        public HashSet<string>? BaseBookmarkNames { get; set; }

        /// <summary>The revised document's bookmark names, in every part, for <see cref="CarryOriginalOnlyBookmarks"/>.</summary>
        public HashSet<string>? RevisedBookmarkNames { get; set; }

        /// <summary>Per-reviewer paragraph alignment and base comment ownership, supplied by the merger.</summary>
        internal IrNodeList<IrReviewerComparison>? ReviewerComparisons { get; init; }
        // Reviewer-owned marker revisions in the whole paragraph currently being emitted.
        internal Dictionary<string, int>? ReplacementMarkerOwners { get; set; }

        public CompositeBookmarkPlan? CompositeBookmarks { get; set; }

        public Dictionary<XElement, int> CompositeBookmarkClones { get; } = new(ReferenceEqualityComparer.Instance);

        /// <summary>A consolidate's paragraphs by the document each was cloned from: a reviewer's index, or -1 for the
        /// base. A numId names a list only in the document that wrote it, so a reviewer's own lists are renumbered in
        /// that reviewer's paragraphs alone (issue #1955). The first claim stands: a table cell or a content control's
        /// block claims its paragraphs before the block around it does.</summary>
        public Dictionary<XElement, int> ParagraphSources { get; } = new(ReferenceEqualityComparer.Instance);

        /// <summary>Claim, in a consolidate, the paragraphs of <paramref name="element"/> no block has claimed yet for
        /// <paramref name="source"/> (see <see cref="ParagraphSources"/>).</summary>
        public void ClaimParagraphs(XElement element, int source)
        {
            if (IsComposite)
                foreach (var paragraph in element.DescendantsAndSelf(W.p))
                    ParagraphSources.TryAdd(paragraph, source);
        }

        /// <summary>Removed tables carried in preserved groups that are already in the output (issue #866).</summary>
        public HashSet<XElement> EmittedCarriedTables { get; } = new();

        /// <summary>Accepted-working-element → ORIGINAL LEFT body element(s) for the narrowly supported
        /// dirty-left delete projection. Unlike <see cref="PreservedOriginals"/>, a block is not
        /// carried from this map verbatim, but for the removals both inputs carry (<see cref="SharedRemovals"/>): its raw
        /// <c>w:ins</c> wrappers are converted to delete-grade markup when the comparison deletes that block.</summary>
        public Dictionary<XElement, List<XElement>>? LeftPreservedOriginals { get; set; }

        /// <summary>Accepted-working-element → ORIGINAL RIGHT body element(s), built only when the LEFT input
        /// carries revisions of its own. Unlike <see cref="PreservedOriginals"/> it is never read on its own:
        /// <see cref="SharedPreservedGroup"/> returns an entry only for a content-equal pair whose LEFT original
        /// carries the same markup (issue #885).</summary>
        public Dictionary<XElement, List<XElement>>? SharedRightPreservedOriginals { get; set; }

        /// <summary>See <see cref="IrPreservedSources.SharedRemovals"/>.</summary>
        public Dictionary<XElement, List<XElement>>? SharedRemovals { get; set; }

        /// <summary>Blocks of the original holding a pending move that is drawn as accepted (<see cref="AcceptHalfDrawnMoves"/>).</summary>
        public HashSet<XElement> AcceptedMoveBlocks { get; } = new();

        /// <summary>The ORIGINAL right group of a content-equal pair when both inputs' originals carry the
        /// same revision markup — a pending change the two documents share — or null. Keeping it is
        /// symmetric, unlike keeping a revision only the right input has. The comparison ignores what each
        /// package numbers independently (revision ids, rsids and paragraph ids) and how its XML is written
        /// (the indentation between elements, issue #1938; attribute order and namespace declarations, #1941).
        /// When the two differ only in what accepting removes in front of the block, the rest is shared.</summary>
        internal List<XElement>? SharedPreservedGroup(XElement leftSrc, XElement rightSrc)
        {
            if (SharedRightPreservedOriginals == null || LeftPreservedOriginals == null ||
                !SharedRightPreservedOriginals.TryGetValue(rightSrc, out var rightGroup) ||
                !LeftPreservedOriginals.TryGetValue(leftSrc, out var leftGroup))
                return null;
            if (Same(leftGroup, rightGroup))
                return rightGroup;
            int leftRemovals = LeadingRemovals(leftGroup), rightRemovals = LeadingRemovals(rightGroup);
            var rest = rightGroup.Skip(rightRemovals).ToList();
            return rest.Descendants().Any(e => TrackedRevisionNames.Contains(e.Name)) &&
                Same(leftGroup.Skip(leftRemovals).ToList(), rest) &&
                // Accepting put the removals' marks into the block, and its original does not have them.
                !leftGroup.Take(leftRemovals).Concat(rightGroup.Take(rightRemovals)).Elements().Any(OutlivesItsParagraph)
                ? rest : null;

            bool Same(List<XElement> left, List<XElement> right) =>
                left.Count == right.Count && !left.Any(AcceptedMoveBlocks.Contains) && left.Zip(right)
                    .All(pair => XNode.DeepEquals(SharedRevisionIdentity(pair.First), SharedRevisionIdentity(pair.Second)));
        }

        internal static XElement SharedRevisionIdentity(XElement original)
        {
            var clone = new XElement(original);
            IrHasher.NormalizeForComparison(clone);
            foreach (var e in clone.DescendantsAndSelf())
            {
                bool tracked = TrackedRevisionNames.Contains(e.Name);
                e.Attributes()
                    .Where(a => a.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal) ||
                                a.Name == W14.paraId || a.Name == W14.textId ||
                                (tracked && (a.Name == W.id || (!a.IsNamespaceDeclaration && a.Name.Namespace != W.w))))
                    .Remove();
            }
            return clone;
        }

        /// <summary>Accepted RIGHT main-body block → raw LEFT whole-block deletion for the narrow inverse
        /// projection. Entries are populated only for direct-body, same-ordinal, fully deleted p/tbl matches;
        /// unlike <see cref="PreservedOriginals"/> this map is consulted only by a literal
        /// <see cref="IrEditOpKind.InsertBlock"/> emission.</summary>
        public Dictionary<XElement, XElement>? LeftDeletedInsertionOriginals { get; set; }

        /// <summary>The ORIGINAL right element group mapped for <paramref name="src"/> under
        /// <c>PreserveInputRevisions</c>, or null (the common case: flag off, a left/composite-sourced
        /// element, or a block with no pre-existing markup).</summary>
        public List<XElement>? PreservedGroup(XElement src) =>
            PreservedOriginals != null && PreservedOriginals.TryGetValue(src, out var group) ? group : null;

        /// <summary>Return a raw LEFT group only when it is safe to project it as a whole-block deletion. The
        /// group may contain ordinary structure (comments/bookmarks/etc.), but every tracked-revision element
        /// must be a <c>w:ins</c> and it must contain no simple fields (which cannot safely sit in a converted
        /// <c>w:del</c>). A source move/property-change needs richer provenance than this whole-block slice can
        /// provide and falls back to the accepted-view renderer.</summary>
        internal List<XElement>? ProjectableLeftDeletionGroup(XElement src)
        {
            if (LeftPreservedOriginals == null || !LeftPreservedOriginals.TryGetValue(src, out var original))
                return null;
            var group = original.Skip(LeadingRemovals(original)).ToList();
            return group.Count > 0 && group.All(member => member.DescendantsAndSelf()
                    .Where(e => TrackedRevisionNames.Contains(e.Name))
                    .All(e => e.Name == W.ins)) &&
                !group.Any(member => member.DescendantsAndSelf(W.fldSimple).Any())
                ? group
                : null;
        }

        /// <summary>The verified raw LEFT deletion to emit as its native insertion at this accepted RIGHT
        /// source block, or null when this is not one of the strict direct-body matches.</summary>
        internal XElement? ProjectableLeftInsertionOriginal(XElement src) =>
            LeftDeletedInsertionOriginals != null && LeftDeletedInsertionOriginals.TryGetValue(src, out var original)
                ? original
                : null;

        // Preserved-identity ids (issue #517): a preserved wrapper keeps its ORIGINAL w:id whenever
        // this render has not already emitted it, so the input's revision identity — which the
        // reversibility proof keys on part-qualified native constituents — survives into the redline.
        // Duplicated emissions (a mark-deleted group member, malformed duplicate input ids) renumber.
        // SeedGeneratedIdsAbovePreservedOriginals keeps NextId() from ever colliding with a kept id.
        private readonly HashSet<string> _usedPreservedIds = new(StringComparer.Ordinal);

        public string PreserveOrRenumberId(string originalId) =>
            _usedPreservedIds.Add(originalId)
                ? originalId
                : NextId().ToString(System.Globalization.CultureInfo.InvariantCulture);

        /// <summary>The redline's ids for the pending changes it keeps from the inputs as they are. One that is redrawn as this
        /// diff's own, as when the revised document drops a paragraph the original has as inserted, is not among them.</summary>
        public HashSet<string> KeptRevisionIds { get; } = new(StringComparer.Ordinal);

        /// <summary>Bump the generated-id counter above every tracked-revision id in the preserved
        /// original maps, so kept original ids and generated ids can never collide.</summary>
        public void SeedGeneratedIdsAbovePreservedOriginals()
        {
            var groups = (PreservedOriginals?.Values ?? Enumerable.Empty<List<XElement>>())
                .Concat(LeftPreservedOriginals?.Values ?? Enumerable.Empty<List<XElement>>())
                .Concat(SharedRightPreservedOriginals?.Values ?? Enumerable.Empty<List<XElement>>())
                .SelectMany(g => g)
                .Concat(LeftDeletedInsertionOriginals?.Values ?? Enumerable.Empty<XElement>());
            foreach (var member in groups)
                foreach (var rev in member.DescendantsAndSelf()
                             .Where(e => TrackedRevisionNames.Contains(e.Name)))
                    if (int.TryParse((string?)rev.Attribute(W.id),
                            System.Globalization.NumberStyles.Integer,
                            System.Globalization.CultureInfo.InvariantCulture, out var id) && id >= _nextId)
                        _nextId = id + 1;
        }

        // Active preserved range ids, shared across emitted clones because one source range can span
        // multiple preserved blocks. The start element name is part of the key: the same malformed input
        // id may legitimately occur in both a move-from and a move-to range. A stack repairs duplicate/nested
        // same-id ranges deterministically while preserving well-formed start/end pairs.
        private readonly Dictionary<(XName StartName, string OriginalId), Stack<string>> _preservedRangeIds = new();

        /// <summary>Remember the id for one preserved range start: the ORIGINAL id when this render
        /// has not used it yet, else a fresh one (duplicate/nested same-id ranges stay independent).</summary>
        public string OpenPreservedRange(XName startName, string originalId)
        {
            string fresh = PreserveOrRenumberId(originalId);
            var key = (startName, originalId);
            if (!_preservedRangeIds.TryGetValue(key, out var ids))
                _preservedRangeIds[key] = ids = new Stack<string>();
            ids.Push(fresh);
            return fresh;
        }

        /// <summary>Close a preserved range, or give an unmatched malformed end marker its own fresh id.</summary>
        public string ClosePreservedRange(XName startName, string originalId)
        {
            var key = (startName, originalId);
            if (_preservedRangeIds.TryGetValue(key, out var ids) && ids.Count > 0)
            {
                string fresh = ids.Pop();
                if (ids.Count == 0)
                    _preservedRangeIds.Remove(key);
                return fresh;
            }
            return NextId().ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        /// <summary>The bucket key of the CURRENTLY-active right source package, used to attribute media-bearing
        /// clones to the package they must be imported FROM. Two-way uses the single key 0 (the right package);
        /// the composite renderer sets it to the contributing reviewer's index per op so <see cref="Render"/>'s
        /// media-import pass (composite path) can copy each clone's parts from the correct reviewer package.</summary>
        public int RightSourceId { get; set; }

        /// <summary>RIGHT-sourced clone roots that may carry image relationship references the base package cannot
        /// resolve, BUCKETED by <see cref="RightSourceId"/> (the source package they were cloned from). After they
        /// are placed in the new body (still the same XElement instances),
        /// <see cref="PackageMerge.MoveRelatedPartsToDestination"/> walks each and remaps ids in place. Only roots
        /// actually containing an r-namespace attribute are recorded, so the common text-only case adds nothing.
        /// In a two-way render every clone lands in bucket 0 (the right package).</summary>
        public Dictionary<int, List<XElement>> RightSourcedClonesBySource { get; } = new();

        /// <summary>RIGHT story-part URI → the OUTPUT part carrying that story: the merged left part
        /// for a matched pair, the freshly-created part for an inserted story, or a wholesale import.
        /// Populated by the header/footer scope renderer and the story-reference rebind pass — see
        /// <see cref="RebindOrStripStoryReferences"/>.</summary>
        public Dictionary<Uri, OpenXmlPart> StoryOutputParts { get; } = new();

        /// <summary>The header and footer parts the story diff rebuilt or inserted, whose comment markers the
        /// comment passes reconcile like the body's (issue #1174).</summary>
        public List<OpenXmlPart> RenderedStoryParts { get; } = new();

        /// <summary>A consolidate's markers some reviewer brought, by kind and bookmark name or comment id, across
        /// every block stream: a second reviewer's same marker is not repeated (issue #1175).</summary>
        public HashSet<string>? CompositeAddedMarkers { get; set; }

        /// <summary>The two-way render's single clone bucket (bucket 0 = the right package). Preserves the original
        /// flat-list API for the two-way <see cref="Render"/> media-import pass; equivalent to the bucket-0 list.
        /// Returns a shared immutable empty sequence when bucket 0 is absent; callers only read (never mutate) the
        /// returned value, so the shared-immutable pattern is safe and allocation-free.</summary>
        public IReadOnlyList<XElement> RightSourcedClones =>
            RightSourcedClonesBySource.TryGetValue(0, out var list) ? list : Array.Empty<XElement>();

        /// <summary>Fresh (author, id, date) attribute triple for one revision element; id ascends from 1.</summary>
        public object[] RevisionAttributes() => new object[]
        {
            new XAttribute(W.author, AuthorOverride ?? Settings.AuthorForRevisions),
            new XAttribute(W.id, _nextId++),
            new XAttribute(W.date, Settings.DateTimeForRevisions),
        };

        /// <summary>Whether <paramref name="revision"/> records this comparison, not a pending change of an input.</summary>
        public bool IsOwnRevision(XElement revision) =>
            (string?)revision.Attribute(W.author) == Settings.AuthorForRevisions &&
            (string?)revision.Attribute(W.date) == Settings.DateTimeForRevisions;

        /// <summary>A fresh revision id (for move-range markers, which carry only an id, not the full triple).</summary>
        public int NextId() => _nextId++;

        private readonly Dictionary<int, string> _moveNames = new();
        private int _nextMoveName = 1;

        /// <summary>The deterministic <c>w:name</c> ("move1", "move2", …) shared by a move group's FROM and TO
        /// halves, keyed by <see cref="IrEditOp.MoveGroupId"/>. Allocated in first-seen order per render, so the
        /// source and destination ops (which carry the same group id) resolve to the SAME name regardless of
        /// which renders first. Mirrors WmlComparer's "move{n}" convention.</summary>
        public string MoveName(int moveGroupId)
        {
            if (!_moveNames.TryGetValue(moveGroupId, out var name))
            {
                name = "move" + _nextMoveName++;
                _moveNames[moveGroupId] = name;
                _generatedMoveNames.Add(name);
            }
            return name;
        }

        private readonly HashSet<string> _generatedMoveNames = new(StringComparer.Ordinal);

        /// <summary>Every move-range name this render has generated through <see cref="MoveName"/>.</summary>
        public IReadOnlySet<string> GeneratedMoveNames => _generatedMoveNames;

        private readonly Dictionary<(int Group, bool Source), IrEditOp> _editedMoveHalves = new();

        /// <summary>Remember the two halves of each moved-and-edited paragraph of a block list, so that either half
        /// can be drawn from the pair (<see cref="EditedMoveContent"/>). A move never leaves its block list, and
        /// move group ids are unique across a render, so each list is indexed before it renders.</summary>
        public void IndexEditedMoves(IEnumerable<IrEditOp> ops)
        {
            foreach (var op in ops)
                if (op.Kind == IrEditOpKind.MoveModifyBlock && op.MoveGroupId is { } group &&
                    op.IsMoveSource is { } source)
                    _editedMoveHalves[(group, source)] = op;
        }

        /// <summary>The indexed source or destination op of a moved-and-edited paragraph, or null.</summary>
        public IrEditOp? EditedMoveHalf(int group, bool source) =>
            _editedMoveHalves.GetValueOrDefault((group, source));

        /// <summary>RIGHT-sourced clone roots that carry a footnote/endnote REFERENCE, bucketed by
        /// <see cref="RightSourceId"/> — the composite renderer's note-id rewrite pass walks these to remap
        /// each reviewer-sourced reference from that reviewer's id space to the base-anchored output space.
        /// Unused (empty) in a two-way render (the rewrite pass only runs in the composite path).</summary>
        public Dictionary<int, List<XElement>> NoteRefClonesBySource { get; } = new();

        /// <summary>Record a RIGHT-sourced clone for media import iff it references any relationship id (an
        /// image embed/link), into the bucket for the currently-active <see cref="RightSourceId"/>. The recorded
        /// element is the live tree node; importing happens post-assembly. Two-way always records into bucket 0.
        /// Also records the clone into <see cref="NoteRefClonesBySource"/> when it carries a footnote/endnote
        /// reference — the composite note-id rewrite's per-reviewer attribution rides the same choke point
        /// every right-sourced clone already passes through — and, in a consolidate, claims the clone's paragraphs
        /// for that source (<see cref="ParagraphSources"/>), as a row or cell a reviewer inserts into a table
        /// another reviewer edits is cloned here.</summary>
        public void RegisterMediaReferences(XElement clone)
        {
            ClaimParagraphs(clone, RightSourceId);
            if (CompositeBookmarks is { } bookmarks)
                foreach (var marker in clone.DescendantsAndSelf().Where(e => e.Name == W.bookmarkStart || e.Name == W.bookmarkEnd))
                {
                    int owner = RightSourceId;
                    if (ReplacementMarkerOwners is { } carried && marker.Parent?.Name == W.ins &&
                        (string?)marker.Parent.Attribute(W.id) is { } id && carried.TryGetValue(id, out int reviewer))
                        owner = reviewer;
                    if (bookmarks.Includes(owner, marker)) CompositeBookmarkClones.TryAdd(marker, owner);
                }
            if (clone.DescendantsAndSelf().Attributes().Any(a => a.Name.Namespace == R.r))
            {
                if (!RightSourcedClonesBySource.TryGetValue(RightSourceId, out var list))
                    RightSourcedClonesBySource[RightSourceId] = list = new List<XElement>();
                list.Add(clone);
            }
            if (clone.DescendantsAndSelf()
                    .Any(e => e.Name == W.footnoteReference || e.Name == W.endnoteReference))
            {
                if (!NoteRefClonesBySource.TryGetValue(RightSourceId, out var refs))
                    NoteRefClonesBySource[RightSourceId] = refs = new List<XElement>();
                refs.Add(clone);
            }
        }

        /// <summary>Call before LEFT content is moved into <paramref name="clone"/> (the replace-gap fusion
        /// of a deleted paragraph's runs into an inserted one). Where the clone is registered for media
        /// import, its current right-sourced children take its place, so the import never walks the left
        /// content: a left relationship id resolved in the right package names whatever right part shares the
        /// id (issue #840 — a deleted picture or object became a second webSettings or endnotes relationship).
        /// Positions are kept, so the per-scope registry slices stay valid. Call it too before the clone's own
        /// children are moved out of it (<see cref="TrackFieldCodeChanges"/>), so the import still reaches them.</summary>
        public void KeepMediaRegistrationToCurrentChildren(XElement clone)
        {
            Narrow(RightSourcedClonesBySource, e => e.DescendantsAndSelf().Attributes().Any(a => a.Name.Namespace == R.r));
            Narrow(NoteRefClonesBySource, e => e.DescendantsAndSelf()
                .Any(n => n.Name == W.footnoteReference || n.Name == W.endnoteReference));

            void Narrow(Dictionary<int, List<XElement>> buckets, Func<XElement, bool> hasReference)
            {
                foreach (var list in buckets.Values)
                {
                    int index;
                    while ((index = list.FindIndex(e => ReferenceEquals(e, clone))) >= 0)
                    {
                        list.RemoveAt(index);
                        list.InsertRange(index, clone.Elements().Where(hasReference));
                    }
                }
            }
        }
    }

    /// <summary>A stretch of a revised run, in text offsets, the run child it belongs to (its <c>w:t</c> or other
    /// child), and the original run properties under it.</summary>
    private readonly record struct AlignedPiece(int TextStart, int TextEnd, XElement? Child, XElement? RPr);

    /// <summary>
    /// Slice retained source XML using the reader's committed text and atomic contributions. Rendering
    /// positions give every atom one unit; public text offsets omit them. Splittable text retains its run
    /// properties, while source-only structure occupies a gap and is claimed once. Unannotated sources
    /// (used by source-text bookmark analysis) retain the ordinary visible-text traversal.
    /// </summary>
    private sealed class SourceRunModel
    {
        // Each segment occupies [Start,End) in rendering positions and [TextStart,TextEnd) in public text
        // offsets. A text segment can be split; an atomic carrier is copied whole; source-only structure has
        // zero width. A container's width is the sum of the reader contributions it contains.
        private readonly List<Segment> _segments = new();

        /// <summary>Indivisible source elements already emitted or represented on this paragraph side.
        /// Field/marker synchronization and ordinary slicing share this claim set.</summary>
        private readonly HashSet<XElement> _claimedSourceElements = new();

        /// <summary>0-based ordinal of each top-level source <c>w:hyperlink</c> element within this paragraph, in
        /// document order, keyed by the source element's reference identity. The LEFT and RIGHT models walk their
        /// paragraphs in the same order, so the Nth hyperlink on each side gets the SAME ordinal — a STABLE
        /// per-source-link id that <see cref="CoalesceAdjacentHyperlinks"/> uses to rejoin ONLY the fragments of
        /// ONE source link (an intra-anchor edit emits its Equal/del/ins pieces under one ordinal), and to keep
        /// genuinely DISTINCT adjacent links (different ordinals) separate even when they share a target.</summary>
        private readonly Dictionary<XElement, int> _hyperlinkOrdinal = new(ReferenceEqualityComparer.Instance);
        private int _nextHyperlinkOrdinal;

        /// <summary>Resolved target (external URI, or <c>"#" + anchor</c> for an internal link; null when a
        /// dangling/unresolvable <c>r:id</c>) of each top-level source <c>w:hyperlink</c>, keyed by reference
        /// identity. Stamped onto emitted fragments as <see cref="SourceLinkTarget"/> so the coalescer can merge a
        /// fully-replaced single link (same target both sides) while keeping a genuine retarget (WC019) split.</summary>
        private readonly Dictionary<XElement, string?> _hyperlinkTarget = new(ReferenceEqualityComparer.Instance);

        /// <summary>
        /// Whether this paragraph has no source structure which is transparent to diff tokens. The whitespace
        /// re-anchoring projection may move a token boundary, so it is allowed only for direct <c>w:r</c> children
        /// containing ordinary text (and optional run properties). This excludes fields, hyperlinks, SDTs, smart
        /// tags, revision wrappers, bookmarks, tabs/breaks/drawings, and pre-existing run-format revisions.
        /// </summary>
        public bool SupportsWhitespaceReanchoring { get; }

        /// <summary>Coordinates used by both slicing and bookmark range comparison, including symbols and
        /// special hyphens. Markers inside an atomic inline use their position within that container.</summary>
        public int? MarkerOffset(XElement marker)
        {
            var segment = _segments.FirstOrDefault(s => s.Element == marker || s.Element.Descendants().Contains(marker));
            if (segment is null) return null;
            int offset = segment.TextStart;
            for (var child = marker; child != segment.Element && child.Parent is not null; child = child.Parent)
                offset += child.ElementsBeforeSelf().Sum(e => _sourceWidths is not null
                    ? _sourceWidths.GetValueOrDefault(e).Text
                    : child.Parent.Name == W.r ? VisibleRunChildTextLength(e) : VisibleRunLevelTextLength(e, 0));
            return offset;
        }

        public int TextLength => _segments.Count == 0 ? 0 : _segments.Max(s => s.TextEnd);
        public bool HasAtomicContent { get; private set; }
        public bool HasRangeMarkers { get; private set; }
        public bool HasEmptyControls => _segments.Any(segment => segment.EmptyControl > 0);

        private readonly Dictionary<XElement, (int Text, int Atoms)>? _sourceWidths;
        private readonly HashSet<XElement>? _atomicCarriers;

        public SourceRunModel(XElement para)
        {
            if (para.Annotation<IrSourceContent>() is { } source)
            {
                _sourceWidths = new(ReferenceEqualityComparer.Instance);
                _atomicCarriers = new(ReferenceEqualityComparer.Instance);
                foreach (var entry in source.Entries)
                {
                    if (entry.Atomic) _atomicCarriers.Add(entry.Source);
                    for (var element = entry.Source; element is not null && element != para; element = element.Parent)
                    {
                        var width = _sourceWidths.GetValueOrDefault(element);
                        _sourceWidths[element] = (width.Text + entry.TextLength, width.Atoms + (entry.Atomic ? 1 : 0));
                    }
                }
            }
            SupportsWhitespaceReanchoring = para.Elements()
                .Where(e => e.Name != W.pPr)
                .All(IsPlainDirectTextRun);
            _para = para;
            Walk();
        }

        private readonly XElement _para;

        /// <summary>Whether simple fields are walked as their run-based equivalent (<see cref="ExpandSimpleFields"/>).</summary>
        private bool _expandSimpleFields;

        /// <summary>Whether the paragraph holds a simple field at run level, walked whole or expanded.</summary>
        public bool HasSimpleFields { get; private set; }

        /// <summary>Whether a changed span on this side reaches inside a simple field holding text: it overlaps
        /// the field's result, or is an insertion point strictly inside it. Spans are rendering positions.</summary>
        public bool EditReachesSimpleField(IEnumerable<(int Start, int End)> changed) =>
            HasSimpleFields && changed.Any(span => _segments.Any(field =>
                field.Kind == SegmentKind.Container && field.Element.Name == W.fldSimple && field.End > field.Start &&
                (span.Start < span.End
                    ? span.Start < field.End && field.Start < span.End
                    : field.Start < span.Start && span.Start < field.End)));

        /// <summary>Walk this paragraph's simple fields as their run-based equivalent from now on, so an edit
        /// inside a cached result is tracked there while the field's code and state are kept once. Rendering
        /// positions do not move (the field's plumbing is zero-width), so spans computed before still apply. It
        /// does nothing once a slice has claimed source elements, since those refer to the segments it was built
        /// from; the fields are then emitted whole into each revision, which still accepts and rejects exactly.</summary>
        public void ExpandSimpleFields()
        {
            if (_expandSimpleFields || !HasSimpleFields || _claimedSourceElements.Count > 0) return;
            _expandSimpleFields = true;
            _segments.Clear();
            _hyperlinkOrdinal.Clear();
            _hyperlinkTarget.Clear();
            _nextHyperlinkOrdinal = 0;
            _linkSegments = null;
            Walk();
        }

        private void Walk()
        {
            int charOffset = 0;
            foreach (var child in _para.Elements().Where(e => e.Name != W.pPr))
                WalkRunLevel(child, ref charOffset, ContainerChain.Empty);
            if (_sourceWidths is not null)
            {
                int text = 0, atoms = 0;
                foreach (var segment in _segments)
                {
                    var width = _sourceWidths.GetValueOrDefault(segment.TextChild ?? segment.OtherChild ?? segment.Element);
                    segment.TextStart = text;
                    segment.Start = text + atoms;
                    text += width.Text;
                    atoms += width.Atoms;
                    segment.AtomCount = width.Atoms;
                    segment.TextEnd = text;
                    segment.End = text + atoms;
                }
                HasAtomicContent = atoms > 0;
            }

            // A control or smart tag that shows nothing gives the comparison nothing to match, so an edit on each side
            // of the redline could carry its own copy. Keep it like a bookmark, which both views share (issue #2040).
            int controls = 0;
            foreach (var segment in _segments.Where(s => s.Kind == SegmentKind.Container &&
                         (s.Element.Name == W.sdt || s.Element.Name == W.smartTag)))
            {
                controls++;
                if (segment.IsZeroWidth && !NeedsEnvelopeMarks(segment.Element))
                    (segment.AlwaysKeep, segment.EmptyControl) = (true, controls);
            }
            HasRangeMarkers = _segments.Any(segment => segment.AlwaysKeep && !IsFieldChar(segment) && !IsInstruction(segment));
        }

        private static bool IsPlainDirectTextRun(XElement element) =>
            element.Name == W.r &&
            element.Elements().All(child =>
                child.Name == W.t ||
                (child.Name == W.rPr && !child.Descendants(W.rPrChange).Any()));

        private void WalkRunLevel(XElement runLevel, ref int charOffset, ContainerChain chain)
        {
            if (_atomicCarriers?.Contains(runLevel) == true)
                _segments.Add(new Segment(runLevel, charOffset, charOffset, SegmentKind.Container) { Chain = chain });
            else if (runLevel.Name == W.r)
            {
                WalkRun(runLevel, ref charOffset, chain);
            }
            else if (runLevel.Name == W.hyperlink)
            {
                // A w:hyperlink wrapping runs. We RECURSE into its run-level children rather than treating it as
                // one atomic blob, recording the hyperlink in the owning chain so its WRAPPER is reconstructed in
                // Slice exactly ONCE per contiguous run group it contributes — even when several token ops overlap
                // its char span (an intra-anchor edit, e.g. changing one word of a multi-run anchor). Before this,
                // the whole hyperlink was re-emitted per overlapping op, doubling/tripling the anchor on the
                // accept/reject paths. A wrapper shell (the element with its attributes but WITHOUT inner content)
                // rides on each leaf segment so the rebuilt runs are re-wrapped. The char span advances exactly as
                // before (sum of descendant w:t lengths), so token char coordinates are unchanged. (Other
                // containers — sdt/smartTag/ins/del — stay atomic but are now claim-tracked in Slice so they too
                // emit once across overlapping ops; only the hyperlink needs intra-anchor splitting to round-trip.)
                // Assign this hyperlink its document-order ordinal (nested hyperlinks are schema-invalid, so only
                // top-level hyperlinks are numbered). Slice stamps the ordinal onto each emitted wrapper clone so
                // the coalescer can rejoin only fragments of the SAME source link.
                _hyperlinkOrdinal[runLevel] = _nextHyperlinkOrdinal++;
                _hyperlinkTarget[runLevel] = ResolveLinkTarget(runLevel);
                var childChain = chain.Append(runLevel);
                bool anyChild = false;
                foreach (var child in runLevel.Elements())
                {
                    anyChild = true;
                    WalkRunLevel(child, ref charOffset, childChain);
                }
                // An empty hyperlink (no run-level children) still needs its wrapper preserved: emit a zero-width
                // segment carrying the shell chain so Slice re-wraps it once.
                if (!anyChild)
                    _segments.Add(new Segment(runLevel, charOffset, charOffset, SegmentKind.ZeroWidth) { Chain = childChain });
            }
            else if (runLevel.Name == W.fldSimple && _expandSimpleFields)
            {
                // A simple field whose cached result an edit reaches is walked as its run-based equivalent, as the
                // reference application writes it: begin, instruction and separator runs, the result's own source
                // runs, then the end. The plumbing is zero-width and the result keeps its source coordinates, so
                // the edit is tracked inside the result while the field's code and state are kept once.
                foreach (var part in ExpandFieldForRevision(runLevel))
                    WalkRunLevel(part, ref charOffset, chain);
            }
            else if (runLevel.Name == W.ins || runLevel.Name == W.del ||
                     runLevel.Name == W.sdt || runLevel.Name == W.smartTag || runLevel.Name == W.fldSimple)
            {
                // Non-hyperlink container (sdt/smartTag/accepted ins-del wrapper/direct simple field): one ATOMIC
                // segment spanning its full inner text, emitted whole. A change to a fldSimple's own code or state
                // is marked as a whole-paragraph structural replacement by FieldEnvelopeDigest, and an edit inside
                // its cached result walks it expanded (above); this branch only carries an unchanged simple field
                // once while adjacent token edits use the correct text offset. Its char
                // span mirrors the reader/tokenizer's transparent recursion, including the special hyphens and
                // valid w:sym glyphs that each contribute one visible character. Counting only descendant w:t
                // nodes makes a suffix edit start one character early after a direct simple field containing one
                // of those run children, so the source slicer can drop or misplace the field/result.
                int start = charOffset;
                charOffset += VisibleTextLength(runLevel);
                HasSimpleFields |= runLevel.Name == W.fldSimple;
                _segments.Add(new Segment(runLevel, start, charOffset, SegmentKind.Container)
                {
                    Chain = chain,
                    // A result-less direct field has no diff token to claim it at an adjacent edit boundary.
                    // Keep it exactly once just like a structural marker; otherwise an unchanged REF/PAGE field
                    // can disappear merely because following prose changed.
                    AlwaysKeep = runLevel.Name == W.fldSimple && start == charOffset,
                });
            }
            else
            {
                // A non-run, non-container run-level element (bookmarkStart/End, proofErr, commentRangeStart…):
                // zero-width, atomic, kept whole. Bookmark markers are flagged AlwaysKeep so a boundary one is
                // never dropped (they are not diff tokens, so the token-driven boundary flags cannot see them).
                _segments.Add(new Segment(runLevel, charOffset, charOffset, SegmentKind.ZeroWidth)
                    { Chain = chain, AlwaysKeep = IsAlwaysKeepMarker(runLevel.Name) });
            }
        }

        /// <summary>A run-level structural marker that is zero-width, NOT a diff token, and must survive every
        /// edit boundary — a bookmark range endpoint or a COMMENT range endpoint. Dropping one would orphan the
        /// marker and dangle its cross-reference (a bookmark's REF field, a comment's <c>w:comment</c>
        /// definition). Carried through the fine token-diff path exactly like a bookmark, then reconciled to
        /// unique/paired/resolved by <see cref="NormalizeComments"/> (the comment analogue of
        /// <see cref="NormalizeBookmarks"/>). (Field plumbing is handled by <see cref="FieldPlumbingKeep"/>; the
        /// <c>commentReference</c> RUN — zero text — is flagged AlwaysKeep where it is walked in
        /// <see cref="WalkRun"/>.)</summary>
        private static bool IsAlwaysKeepMarker(XName name) =>
            name == W.bookmarkStart || name == W.bookmarkEnd ||
            name == W.commentRangeStart || name == W.commentRangeEnd;

        /// <summary>Field plumbing (<c>w:fldChar</c>/<c>w:instrText</c>/<c>w:delInstrText</c>) — zero-width, not a
        /// diff token, so it must never be dropped at an edit boundary (that orphans the field and dangles its
        /// cross-reference). <c>NormalizeFields</c> re-homes any plumbing that lands in the wrong revision
        /// context back to the field's own context.</summary>
        private static bool FieldPlumbingKeep(XName name) =>
            name == W.fldChar || name == W.instrText || name == W.delInstrText;

        private void WalkRun(XElement run, ref int charOffset, ContainerChain chain)
        {
            // A run can contain multiple w:t / w:tab / w:br / drawing children. We emit one segment per child
            // so a span boundary inside the run splits at child granularity, and a w:t segment can split inside.
            bool any = false;
            foreach (var child in run.Elements().Where(e => e.Name != W.rPr))
            {
                any = true;
                if (child.Name == W.t && (_sourceWidths is null || _sourceWidths.GetValueOrDefault(child).Text > 0))
                {
                    string text = child.Value;
                    int start = charOffset;
                    charOffset += text.Length;
                    _segments.Add(new Segment(run, start, charOffset, SegmentKind.RunText) { TextChild = child, Chain = chain });
                }
                else if (child.Name == W.fldSimple || IsContainer(child.Name))
                {
                    // A simple field's cached result advances the offset by its text (tokenizer recurses too).
                    int start = charOffset;
                    foreach (var t in child.Descendants(W.t))
                        charOffset += t.Value.Length;
                    _segments.Add(new Segment(run, start, charOffset, SegmentKind.RunOther) { OtherChild = child, Chain = chain });
                }
                else if (child.Name == W.noBreakHyphen || child.Name == W.softHyphen || child.Name == W.sym)
                {
                    // N7/N8: the IR reads these as a SINGLE text character (U+2011 / U+00AD / the symbol glyph), so
                    // the slicer MUST advance the char counter by 1 to stay aligned with the tokenizer — else a
                    // boundary slice over this run is off by one and drops an adjacent character (the reject of a
                    // "Company‑Controlled Intellectual" run dropped the "I"). Emitted whole as its source element.
                    int start = charOffset;
                    charOffset += child.Name != W.sym || IsVisibleSym(child) ? 1 : 0;
                    _segments.Add(new Segment(run, start, charOffset, SegmentKind.RunOther) { OtherChild = child, Chain = chain });
                }
                else
                {
                    // tab/break/drawing/noteref/field-plumbing/commentReference — zero-width run child. Field
                    // plumbing (w:fldChar/w:instrText/w:delInstrText) AND a w:commentReference are AlwaysKeep:
                    // like a bookmark marker neither is a diff token, so one clustered at an edit boundary would
                    // otherwise be dropped — orphaning the field/comment and dangling its cross-reference (editing
                    // text BEFORE a REF field dropped the whole field; editing a commented word dropped the
                    // reference). NormalizeFields re-homes field plumbing; NormalizeComments reconciles the
                    // comment reference. The visible field RESULT is ordinary tokenized text and is unaffected.
                    _segments.Add(new Segment(run, charOffset, charOffset, SegmentKind.RunOther)
                        { OtherChild = child, Chain = chain,
                          AlwaysKeep = FieldPlumbingKeep(child.Name) || child.Name == W.commentReference });
                }
            }
            if (!any)
                _segments.Add(new Segment(run, charOffset, charOffset, SegmentKind.RunOther) { Chain = chain });
        }

        private static bool IsContainer(XName n) =>
            n == W.hyperlink || n == W.ins || n == W.del || n == W.sdt || n == W.smartTag;

        /// <summary>
        /// Visible character length of an atomic source container. This intentionally mirrors the reader's
        /// <see cref="IrReader.InlineWalker"/> / <see cref="IrReader.EmitRunChild"/> topology instead of simply
        /// summing descendant <c>w:t</c> nodes: textbox bodies and opaque containers can contain text in their
        /// raw XML yet are zero-width in the tokenizer's coordinate space. Literal text contributes its UTF-16
        /// length, the two special hyphen elements each contribute one character, and only a valid BMP
        /// <c>w:sym/@w:char</c> contributes one. An invalid symbol is modeled as zero-width opaque content and
        /// must not move a source-slice boundary.
        /// </summary>
        private static int VisibleTextLength(XElement container) => VisibleRunLevelTextLength(container, 0);

        private static int VisibleRunLevelTextLength(XElement element, int sdtDepth)
        {
            if (element.Name == W.r)
            {
                int length = 0;
                foreach (var child in element.Elements())
                    if (child.Name != W.rPr)
                        length += VisibleRunChildTextLength(child);
                return length;
            }

            if (element.Name == W.hyperlink || element.Name == W.ins || element.Name == W.del)
                return element.Elements().Sum(child => VisibleRunLevelTextLength(child, sdtDepth));

            if (element.Name == W.fldSimple)
                return element.Elements().Where(child => child.Name != W.fldData)
                    .Sum(child => VisibleRunLevelTextLength(child, sdtDepth));

            // Keep this depth cap aligned with IrReader.MaxSdtDepth. At the cap the reader preserves an inline
            // content-control envelope opaquely, so none of its descendant raw text has a tokenizer coordinate.
            if (element.Name == W.sdt)
            {
                if (sdtDepth >= 64)
                    return 0;
                var content = element.Element(W.sdtContent);
                return content is null
                    ? 0
                    : content.Elements().Sum(child => VisibleRunLevelTextLength(child, sdtDepth + 1));
            }

            if (element.Name == W.smartTag)
            {
                if (sdtDepth >= 64)
                    return 0;
                return element.Elements().Where(child => child.Name != W.smartTagPr)
                    .Sum(child => VisibleRunLevelTextLength(child, sdtDepth + 1));
            }

            // Non-run-level elements are either reader-dropped or modeled as one zero-width atomic inline:
            // drawing/pict/textbox, tabs/breaks/note refs, field plumbing, and arbitrary opaque XML all land here.
            return 0;
        }

        private static int VisibleRunChildTextLength(XElement child)
        {
            if (child.Name == W.t)
                return child.Value.Length;
            if (child.Name == W.noBreakHyphen || child.Name == W.softHyphen)
                return 1;
            return child.Name == W.sym && IsVisibleSym(child) ? 1 : 0;
        }

        private static bool IsVisibleSym(XElement sym) => XmlText.SymbolText(sym).Length > 0;

        /// <summary>Resolve a source <c>w:hyperlink</c>'s target, mirroring <c>IrReader.BuildHyperlink</c>: an
        /// <c>@r:id</c> resolves against the owning part's hyperlink relationships to the external URI (the part is
        /// stashed as an annotation on the source tree root by <c>IrReader.Read</c>; a dangling/unresolvable id
        /// yields null); otherwise an <c>@w:anchor</c> internal link uses the convention <c>"#" + anchor</c>.
        /// Returns null when neither is present or an <c>r:id</c> cannot be resolved — the coalescer then declines
        /// to merge on the target basis (conservative), so a fully-replaced link only rejoins when its target is
        /// known and identical on both sides.</summary>
        private static string? ResolveLinkTarget(XElement hyperlink)
        {
            var relId = (string?)hyperlink.Attribute(R.id);
            if (relId != null)
            {
                var part = hyperlink.AncestorsAndSelf().Last().Annotation<OpenXmlPart>();
                if (part != null)
                    foreach (var rel in part.HyperlinkRelationships)
                        if (rel.Id == relId)
                            return rel.Uri?.ToString();
                return null;   // dangling/unresolvable r:id → unknown target.
            }
            var anchor = (string?)hyperlink.Attribute(W.anchor);
            return anchor != null ? "#" + anchor : null;
        }

        /// <summary>Render content in the half-open position interval, plus source-only structure at its
        /// boundaries. Text occupies UTF-16 units; each atomic token occupies one unit. Shared markers are
        /// scheduled across both views before slicing; claimed source elements are emitted exactly once.
        /// Source runs and hyperlink shells are reconstructed around the selected children.</summary>
        public List<XElement> Slice(int start, int end) => Scan(start, end, claimOnlyKeys: null);

        private List<Segment>? _linkSegments;

        /// <summary>The source hyperlinks holding content in the rendering span [start, end), one per segment.
        /// Content segments tile the paragraph in document order, so the linked ones overlapping the span are
        /// the run that ends with the last one starting before <paramref name="end"/>: a binary search, not a
        /// scan, because a moved-and-edited paragraph asks once per token.</summary>
        public IEnumerable<XElement> HyperlinksIn(int start, int end)
        {
            _linkSegments ??= _segments
                .Where(s => s.End > s.Start && s.Chain.Count > 0 && s.Chain[0].Name == W.hyperlink).ToList();
            int lo = 0, hi = _linkSegments.Count;
            while (lo < hi)
            {
                int mid = (lo + hi) / 2;
                if (_linkSegments[mid].Start < end) lo = mid + 1;
                else hi = mid;
            }
            for (int i = lo - 1; i >= 0 && _linkSegments[i].End > start; i--)
                yield return _linkSegments[i].Chain[0];
        }

        /// <summary>
        /// Mark as emitted, without emitting them, the always-kept markers of this side's span that the other side's
        /// copy stands in for: the markers whose <see cref="MarkerKey"/> is in <paramref name="representedKeys"/>
        /// (the same field plumbing, bookmark or comment endpoint the other side's slice of the same span just
        /// emitted, <see cref="LastEmittedMarkerKeys"/>). An Equal span emits only the right side's runs, so the left
        /// side's copies of those markers are already in the output, at the same place; a later Delete starting at
        /// the span's end must not emit them a second time (issue #1156). A marker whose counterpart sits elsewhere
        /// (a bookmark moved within the paragraph) is not represented and stays for a later op of this side. The span bounds
        /// follow <see cref="Slice"/>. A marker only this side carries is left unclaimed
        /// for a later op of this side.
        /// </summary>
        public void ClaimRepresented(int start, int end, ISet<string> representedKeys) =>
            Scan(start, end, representedKeys);

        // One-sided range endpoints can lie wholly inside a stable span. Retain their source positions and
        // revision ownership. Nested hyperlinks are schema-invalid and cannot be rejoined by the existing
        // container coalescer; their markers remain on the ordinary source-preservation path.
        public IEnumerable<IGrouping<int, XElement>> UnrepresentedMarkers(int start, int end, ISet<string> represented)
        {
            return _segments.Where(segment => segment.Start >= start && segment.Start <= end && segment.IsZeroWidth && segment.Chain.Count <= 1)
                .Where(segment => segment.AlwaysKeep && !IsFieldChar(segment) && !IsInstruction(segment))
                .Where(segment => MarkerKey(segment) is { } key && key != "bookmark:_GoBack" && !represented.Contains(key))
                .Where(segment => !_claimedSourceElements.Contains(segment.OtherChild ?? segment.Element))
                .GroupBy(segment => segment.Start, segment => segment.OtherChild ?? segment.Element);
        }

        /// <summary>A synchronized source boundary: a field character with its instruction/adjacent markers,
        /// or a standalone range endpoint. Position is in rendering coordinates. Field groups related
        /// characters; negative ids identify spanning fields or independently paired markers.</summary>
        public sealed record SourceBoundary(
            string Type, int Position, IReadOnlyList<SourceBoundaryItem> Items,
            int Field, bool InInstruction)
        {
            /// <summary>The <c>w:fldChar</c> and the instruction runs right after it.</summary>
            public IEnumerable<XElement> Core => Items.Where(item => item.IsCore).Select(item => item.Element);

            public XElement? Primary => Items.FirstOrDefault(item => item.IsCore && !item.AfterFieldChar)?.Element;

            /// <summary>Every source element the character is made of: its core and the markers beside it.</summary>
            public IEnumerable<XElement> Members => Items.Select(item => item.Element);

            /// <summary>The character's type and whether instruction runs follow it: what the other side's copy
            /// must match for the two to be one character.</summary>
            public string CoreSignature => Type + (Items.Any(item => item.Key == "instr") ? "+instr" : "");
        }

        /// <summary>One source element of a field character, in document order: the <c>w:fldChar</c> or an
        /// instruction run (<see cref="IsCore"/>), or a marker next to it at its position (a bookmark or comment
        /// range endpoint, a comment reference, a proofing mark or a rendered page break). <see cref="Key"/> is
        /// its identity on both sides (<c>fldChar</c>, <c>instr</c>, a bookmark by name, a comment by id, a proofing
        /// mark by type); <see cref="AfterFieldChar"/> whether it follows the <c>w:fldChar</c>; <see cref="Nested"/>
        /// whether it sits in a container inside another (a hyperlink nested in a hyperlink).</summary>
        public sealed record SourceBoundaryItem(XElement Element, string Key, bool IsCore, bool AfterFieldChar, bool Nested);

        /// <summary>The paragraph's field characters in document order, or null when an instruction run follows no
        /// field character at its position (the characters cannot be told apart then). Field characters inside an
        /// atomic container (a content control, a simple field) are not segments and are not listed.
        /// <para>A marker at a field character's position belongs to it when nothing but other such markers (or an
        /// empty run) separates them: one right before the character, or after it or among its instruction runs.
        /// A marker between two field characters at one position goes with the first. Emitting the markers both
        /// sides carry with the character keeps them on their side of it in both views: a bookmark ending after a
        /// caption's <c>SEQ</c> field still encloses the field's end.</para></summary>
        public List<SourceBoundary>? SourceBoundaries()
        {
            var result = new List<SourceBoundary>();
            var attached = new HashSet<int>();
            var open = new List<(bool Separated, int Field)>();
            int nextField = 0;
            for (int i = 0; i < _segments.Count; i++)
            {
                var seg = _segments[i];
                if (!IsFieldChar(seg))
                {
                    if (IsInstruction(seg) && !attached.Contains(i))
                        return null;
                    continue;
                }

                // Markers right before the character at its position, not already taken by an earlier one.
                int first = i;
                while (first > 0 && !attached.Contains(first - 1) && _segments[first - 1].Start == seg.Start &&
                       (IsAttachableMarker(_segments[first - 1]) || IsEmptyRun(_segments[first - 1])))
                    first--;
                // The character, its instruction runs, and the markers after or among them at its position.
                int last = i;
                while (last + 1 < _segments.Count && _segments[last + 1].Start == seg.Start &&
                       (IsInstruction(_segments[last + 1]) || IsAttachableMarker(_segments[last + 1]) ||
                        IsEmptyRun(_segments[last + 1])))
                    last++;

                var items = new List<SourceBoundaryItem>();
                for (int j = first; j <= last; j++)
                {
                    attached.Add(j);
                    var member = _segments[j];
                    if (IsEmptyRun(member))
                        continue;
                    var element = member.OtherChild ?? member.Element;
                    bool nested = member.Chain.Count > 1;
                    items.Add(IsFieldChar(member) ? new SourceBoundaryItem(element, "fldChar", true, false, nested)
                        : IsInstruction(member) ? new SourceBoundaryItem(element, "instr", true, true, nested)
                        : new SourceBoundaryItem(element,
                            element.Name.LocalName + ":" + (MarkerKey(member) ?? (string?)element.Attribute(W.type)), false, j > i, nested));
                }

                var type = (string?)seg.OtherChild!.Attribute(W.fldCharType) ?? "";
                bool inInstruction = open.Take(open.Count - (type == "begin" ? 0 : 1)).Any(f => !f.Separated);
                int field;
                if (type == "begin")
                {
                    field = open.Count == 0 ? nextField++ : open[0].Field;
                    open.Add((false, field));
                }
                else if (open.Count == 0)
                    field = -1;   // closes or separates a field opened in another paragraph
                else
                {
                    field = open[^1].Field;
                    if (type == "separate")
                        open[^1] = (true, field);
                    else if (type == "end")
                        open.RemoveAt(open.Count - 1);
                }

                result.Add(new SourceBoundary(type, seg.Start, items, field, inInstruction));
                i = last;
            }
            return result;
        }

        public List<SourceBoundary> StandaloneMarkers(IEnumerable<SourceBoundary> fields)
        {
            var attached = fields.SelectMany(field => field.Members).ToHashSet();
            return _segments.Where(segment => segment.IsZeroWidth && segment.AlwaysKeep)
                .Where(segment => !attached.Contains(segment.OtherChild ?? segment.Element))
                .Where(segment => !IsFieldChar(segment) && !IsInstruction(segment) && MarkerKey(segment) is not null)
                .Select(segment =>
                {
                    var element = segment.OtherChild ?? segment.Element;
                    string key = element.Name.LocalName + ":" + MarkerKey(segment);
                    return new SourceBoundary(key, segment.Start,
                        new[] { new SourceBoundaryItem(element, key, true, false, segment.Chain.Count > 1) }, -2, false);
                }).ToList();
        }

        public List<SourceBoundary> OrderBoundaries(IEnumerable<SourceBoundary> boundaries)
        {
            var order = _segments.Select((segment, index) => (Element: segment.OtherChild ?? segment.Element, index))
                .GroupBy(item => item.Element).ToDictionary(group => group.Key, group => group.First().index);
            return boundaries.OrderBy(boundary => order[boundary.Members.First()]).ToList();
        }

        private static bool IsFieldChar(Segment seg) => seg.Kind == SegmentKind.RunOther && seg.OtherChild?.Name == W.fldChar;

        private static bool IsInstruction(Segment seg) =>
            seg.Kind == SegmentKind.RunOther && (seg.OtherChild?.Name == W.instrText || seg.OtherChild?.Name == W.delInstrText);

        private static bool IsEmptyRun(Segment seg) => seg.Kind == SegmentKind.RunOther && seg.OtherChild is null;

        /// <summary>A proofing mark or a rendered page break: zero-width, no diff token, and no content of the
        /// paragraph's (the reader drops both).</summary>
        private static bool IsLayoutMark(Segment seg) =>
            (seg.Kind == SegmentKind.ZeroWidth && seg.Element.Name == W.proofErr) ||
            (seg.Kind == SegmentKind.RunOther && seg.OtherChild?.Name == W.lastRenderedPageBreak);

        /// <summary>A zero-width marker that is no diff token: a bookmark or comment range endpoint, a comment
        /// reference, a proofing mark or a rendered page break.</summary>
        private static bool IsAttachableMarker(Segment seg) =>
            seg.IsZeroWidth && seg.Kind != SegmentKind.Container &&
            ((seg.AlwaysKeep && !IsFieldChar(seg) && !IsInstruction(seg)) || IsLayoutMark(seg));

        /// <summary>Keep the slices of this model from emitting these source elements of a field character: they
        /// are emitted on their own (<see cref="EmitSourceBoundary"/>), or the other side's copy stands in for
        /// them.</summary>
        public void WithholdSourceBoundary(IEnumerable<XElement> members) => _claimedSourceElements.UnionWith(members);

        /// <summary>Whether a slice has already written <paramref name="boundary"/>.</summary>
        public bool IsClaimed(SourceBoundary boundary) => boundary.Members.Any(_claimedSourceElements.Contains);

        /// <summary>The run-level elements of a field character's <paramref name="members"/>, bare, in source order,
        /// inside clones of the containers (a hyperlink) that hold them in the source.</summary>
        public List<XElement> EmitSourceBoundary(IReadOnlyCollection<XElement> members) =>
            Scan(0, 0, null, members as ISet<XElement> ?? members.ToHashSet());

        private List<XElement> Scan(int start, int end, ISet<string>? claimOnlyKeys,
            ISet<XElement>? onlyMembers = null)
        {
            var result = new List<XElement>();
            if (claimOnlyKeys is null) _emittedMarkerKeys.Clear();

            // Two-level grouping. INNER: consecutive RunText/RunOther segments sharing the SAME source run are
            // rebuilt into one w:r (so a split w:t and its siblings keep one run + its rPr). OUTER: consecutive
            // run-level pieces sharing the SAME owning container chain (e.g. the same w:hyperlink, by reference
            // identity) are collected and emitted under a SINGLE clone of that chain's wrapper shells. So a
            // hyperlink's wrapper is reconstructed EXACTLY ONCE per contiguous run group it contributes to this
            // slice — even when its anchor spans several source runs, and even when several token ops overlap its
            // char span (an intra-anchor edit). Before this, the whole hyperlink was re-emitted per overlapping
            // op, doubling/tripling the anchor on accept/reject.
            ContainerChain groupChain = ContainerChain.Empty;
            var groupChildren = new List<XElement>();          // run-level children to wrap in groupChain
            XElement? currentRun = null;
            XElement? rebuilt = null;

            void FlushRun()
            {
                if (rebuilt != null && rebuilt.Elements().Any(e => e.Name != W.rPr))
                    groupChildren.Add(rebuilt);
                rebuilt = null;
                currentRun = null;
            }

            void FlushGroup()
            {
                FlushRun();
                if (groupChildren.Count > 0)
                {
                    // Wrap the collected children in clones of each container shell (outermost first), so e.g.
                    // <w:hyperlink …><w:r>our </w:r><w:r>website</w:r></w:hyperlink> with the original attributes.
                    object content = groupChildren.ToArray();
                    for (int i = groupChain.Count - 1; i >= 0; i--)
                    {
                        var shell = groupChain[i];
                        var wrapper = new XElement(shell.Name, shell.Attributes(), content);
                        // Tag a hyperlink wrapper with its source-link ordinal (a TRANSIENT pt: marker the
                        // coalescer reads and then strips) so adjacent emitted fragments are rejoined ONLY when
                        // they came from the SAME source w:hyperlink — never two distinct links sharing a target.
                        if (shell.Name == W.hyperlink && _hyperlinkOrdinal.TryGetValue(shell, out int ord))
                        {
                            wrapper.SetAttributeValue(SourceLinkId, ord);
                            // Also stamp the resolved target so the coalescer can merge a fully-replaced link
                            // (same target both sides) yet keep a genuine retarget split. A null target sets
                            // nothing (SetAttributeValue(_, null) is a no-op), leaving the run un-mergeable on the
                            // target basis — the conservative default.
                            if (_hyperlinkTarget.TryGetValue(shell, out var tgt) && tgt != null)
                                wrapper.SetAttributeValue(SourceLinkTarget, tgt);
                        }
                        content = wrapper;
                    }
                    if (content is XElement single)
                        result.Add(single);
                    else
                        foreach (var c in (XElement[])content)
                            result.Add(c);
                }
                groupChildren = new List<XElement>();
                groupChain = ContainerChain.Empty;
            }

            void StartGroupIfNeeded(ContainerChain chain)
            {
                // A change of owning chain ends the current wrapper group (so a run leaving/entering a hyperlink
                // starts a fresh wrapper). The top-level (empty) chain groups plain runs together too.
                if (groupChildren.Count > 0 || currentRun != null)
                {
                    if (!groupChain.SameAs(chain))
                        FlushGroup();
                }
                groupChain = chain;
            }

            foreach (var seg in _segments)
            {
                bool overlaps;
                if (onlyMembers is not null)
                    overlaps = seg.Kind != SegmentKind.RunText && onlyMembers.Contains(seg.OtherChild ?? seg.Element);
                else
                    // Content owns a half-open interval. Source-only structure (field plumbing, markers,
                    // shape definitions, layout metadata) belongs to a gap, including paragraph edges.
                    // The claim set preserves exactly one copy when adjacent intervals share that gap.
                    // An empty request selects gap structure only, even inside a positive-width segment.
                    overlaps = seg.IsZeroWidth ? seg.Start >= start && seg.Start <= end
                        : start < end && seg.Start < end && seg.End > start;

                if (claimOnlyKeys is not null)
                {
                    // Claim-only scan: record the represented always-kept markers as emitted, emit nothing.
                    if (overlaps && seg.IsZeroWidth && seg.AlwaysKeep &&
                        MarkerKey(seg) is { } represented && claimOnlyKeys.Contains(represented))
                        _claimedSourceElements.Add(seg.OtherChild ?? seg.Element);
                    continue;
                }

                // Shared gaps and explicit field emission can encounter the same source again. Claim the
                // specific child rather than its run, so distinct atoms in a run stay independent.
                if (overlaps && onlyMembers is null && (seg.IsZeroWidth || seg.AtomCount > 0) && seg.Kind != SegmentKind.Container)
                {
                    var key = seg.OtherChild ?? seg.Element;
                    if (key != null && !_claimedSourceElements.Add(key))
                        overlaps = false;
                }

                // An ATOMIC Container segment (sdt/smartTag/ins/del) spans a char range several token ops can
                // overlap (an intra-container edit). Emitting it per op would double it, so claim it exactly once
                // (the first op to overlap it wins); later overlapping ops skip it. Keyed by element identity.
                if (overlaps && onlyMembers is null && seg.Kind == SegmentKind.Container)
                {
                    if (!_claimedSourceElements.Add(seg.Element))
                        overlaps = false;
                }

                if (!overlaps)
                {
                    if (seg.Kind == SegmentKind.Container || seg.Kind == SegmentKind.ZeroWidth)
                        FlushRun();
                    continue;
                }

                if (seg.IsZeroWidth && seg.AlwaysKeep && MarkerKey(seg) is { } emittedKey)
                    _emittedMarkerKeys.Add(emittedKey);

                switch (seg.Kind)
                {
                    case SegmentKind.ZeroWidth:
                        // A zero-width marker (incl. an empty hyperlink shell) is its own run-level piece; it joins
                        // its owning chain group so a bookmark inside a hyperlink stays inside the wrapper.
                        StartGroupIfNeeded(seg.Chain);
                        FlushRun();
                        groupChildren.Add(new XElement(seg.Element));
                        break;

                    case SegmentKind.Container:
                        // Atomic non-hyperlink container: emitted whole under its own (parent) chain.
                        StartGroupIfNeeded(seg.Chain);
                        FlushRun();
                        groupChildren.Add(new XElement(seg.Element));
                        break;

                    case SegmentKind.RunText:
                    case SegmentKind.RunOther:
                    {
                        StartGroupIfNeeded(seg.Chain);
                        if (!ReferenceEquals(currentRun, seg.Element))
                        {
                            FlushRun();
                            currentRun = seg.Element;
                            rebuilt = new XElement(W.r);
                            var rPr = seg.Element.Element(W.rPr);
                            if (rPr != null)
                                rebuilt.Add(new XElement(rPr));
                        }
                        if (seg.Kind == SegmentKind.RunText && seg.TextChild != null)
                        {
                            // Possibly-split text: take the overlap [max(start,seg.Start), min(end,seg.End)).
                            int s = Math.Max(start, seg.Start);
                            int e = Math.Min(end, seg.End);
                            string full = seg.TextChild.Value;
                            string piece = full.Substring(s - seg.Start, e - s);
                            var t = new XElement(W.t, piece);
                            if (PreserveSpace(piece))
                                t.Add(new XAttribute(XNamespace.Xml + "space", "preserve"));
                            rebuilt!.Add(t);
                        }
                        else if (seg.OtherChild != null)
                        {
                            rebuilt!.Add(new XElement(seg.OtherChild));
                        }
                        break;
                    }
                }
            }
            FlushGroup();
            return result;
        }

        /// <summary>The <c>w:rPr</c> of the source run whose text covers char position <paramref name="at"/>,
        /// cloned (or null if that run has none / no segment covers the position). Used to recover the LEFT/old
        /// run properties for a FormatChanged span's <c>w:rPrChange</c>.</summary>
        public XElement? RPrAtTextOffset(int at) => RPrAtPosition(at, textOffset: true);

        public XElement? RPrAtPosition(int at) => RPrAtPosition(at, textOffset: false);

        /// <summary>
        /// For each source run of <paramref name="model"/>, a content-equal paragraph, the run properties this
        /// paragraph has under each of its parts, in order: for its text, those of every run here covering the same
        /// text offsets (clipped to them); for any other run child (a symbol, tab, break, drawing, field character),
        /// those of the run here holding the same child at the same offset, the nth such for the nth. A run inside a
        /// text box or an atomic container is not part of <paramref name="model"/> and has no entry (issue #1784).
        /// </summary>
        public Dictionary<XElement, List<AlignedPiece>> AlignRunsOf(SourceRunModel model)
        {
            var result = new Dictionary<XElement, List<AlignedPiece>>(ReferenceEqualityComparer.Instance);
            var texts = _segments.Where(segment => segment.Kind == SegmentKind.RunText).ToList();
            var slots = new Dictionary<(SegmentKind, int, XName?), List<Segment>>();
            foreach (var segment in _segments.Where(segment => segment.Kind != SegmentKind.RunText))
            {
                var key = (segment.Kind, segment.TextStart, segment.OtherChild?.Name);
                if (!slots.TryGetValue(key, out var list))
                    slots[key] = list = new List<Segment>();
                list.Add(segment);
            }
            var seen = new Dictionary<(SegmentKind, int, XName?), int>();
            foreach (var segment in model._segments)
            {
                if (!result.TryGetValue(segment.Element, out var pieces))
                    result[segment.Element] = pieces = new List<AlignedPiece>();
                if (segment.Kind == SegmentKind.RunText)
                {
                    // Text segments are in offset order: start at the first one ending after this segment starts.
                    int low = 0, high = texts.Count;
                    while (low < high)
                    {
                        int middle = (low + high) / 2;
                        if (texts[middle].TextEnd <= segment.TextStart) low = middle + 1; else high = middle;
                    }
                    for (int i = low; i < texts.Count && texts[i].TextStart < segment.TextEnd; i++)
                        pieces.Add(new AlignedPiece(Math.Max(texts[i].TextStart, segment.TextStart),
                            Math.Min(texts[i].TextEnd, segment.TextEnd), segment.TextChild, texts[i].Element.Element(W.rPr)));
                    continue;
                }
                var slot = (segment.Kind, segment.TextStart, segment.OtherChild?.Name);
                seen.TryGetValue(slot, out var ordinal);
                seen[slot] = ordinal + 1;
                var match = slots.TryGetValue(slot, out var candidates) && ordinal < candidates.Count ? candidates[ordinal] : null;
                pieces.Add(new AlignedPiece(segment.TextStart, segment.TextEnd, segment.OtherChild,
                    match is not null ? match.Element.Element(W.rPr) : RPrAtTextOffset(segment.TextStart)));
            }
            return result;
        }

        private XElement? RPrAtPosition(int at, bool textOffset)
        {
            int Start(Segment segment) => textOffset ? segment.TextStart : segment.Start;
            int End(Segment segment) => textOffset ? segment.TextEnd : segment.End;
            var hit = _segments.FirstOrDefault(segment => segment.Kind == SegmentKind.RunText &&
                Start(segment) <= at && at < End(segment));
            hit ??= _segments.FirstOrDefault(segment => Start(segment) <= at &&
                (at < End(segment) || (Start(segment) == End(segment) && Start(segment) == at)));
            return hit?.Element.Element(W.rPr) is { } rPr ? new XElement(rPr) : null;
        }

        /// <summary>Char positions STRICTLY inside <c>(start,end)</c> where the covering source run's old-rPr —
        /// as it would be stamped by <c>ApplyRPrChange</c> (StripUnids-normalized) — CHANGES value: the LEFT
        /// source-run FORMAT boundaries a FormatChanged span must be split at. A single-format span (one run, or
        /// several runs with identical rPr) yields none, so the emitted markup is byte-identical to the pre-split
        /// renderer; a heterogeneous span (e.g. a bold run then an italic run) yields one cut per format change so
        /// each emitted sub-run carries the correct old formatting for its region and reject restores EVERY left
        /// format. Boundaries are ascending. Comparison is on the RAW StripUnids(rPr) — the exact value the
        /// rPrChange restores — so an unmodeled-only difference still cuts (reject ≡ left is a property-byte
        /// invariant here, not modeled-only).</summary>
        public IReadOnlyList<int> FormatBoundaries(int start, int end)
        {
            var cuts = new List<int>();
            XElement? prev = null;
            bool have = false;
            foreach (var seg in _segments)
            {
                if (seg.Kind != SegmentKind.RunText || seg.End <= start || seg.Start >= end)
                    continue;
                var rPr = seg.Element.Element(W.rPr);
                // seg.Start is the boundary between this run's text region and the previous one. Only an INTERIOR
                // boundary that lands a genuine format change is a cut; a boundary at (or before) `start` is the
                // span start, not a cut. Consecutive segments of the SAME run share an rPr ⇒ never cut.
                if (have && seg.Start > start && seg.Start < end && !SameStampedRPr(prev, rPr))
                    cuts.Add(seg.Start);
                prev = rPr;
                have = true;
            }
            return cuts;
        }

        /// <summary>Whether two source-run <c>w:rPr</c> would stamp an IDENTICAL <c>w:rPrChange</c> inner —
        /// compared exactly as <c>ApplyRPrChange</c> builds it (StripUnids over a clone; absent ⇒ empty rPr).</summary>
        internal static bool SameStampedRPr(XElement? a, XElement? b) =>
            XNode.DeepEquals(NormalizedStampedRPr(a), NormalizedStampedRPr(b));

        private static XElement NormalizedStampedRPr(XElement? rPr) =>
            rPr != null
                ? StripUnids(new XElement(W.rPr, rPr.Attributes(), rPr.Elements()))
                : new XElement(W.rPr);

        internal static bool PreserveSpace(string s) =>
            s.Length > 0 && (char.IsWhiteSpace(s[0]) || char.IsWhiteSpace(s[^1]));

        private enum SegmentKind { RunText, RunOther, ZeroWidth, Container }

        /// <summary>The (possibly empty) chain of run-level container wrappers — outermost first — owning a
        /// segment, e.g. the <c>w:hyperlink</c> a run sits inside. Reference-identity based: two segments share a
        /// chain iff they came from the SAME wrapper element(s), so Slice re-wraps runs from one hyperlink
        /// together and starts a fresh wrapper for a different (or no) hyperlink. Immutable; <see cref="Empty"/>
        /// is the no-wrapper chain. Cheap shells (only the chain depth matters; clones are minted in Slice).</summary>
        private sealed class ContainerChain
        {
            public static readonly ContainerChain Empty = new(System.Array.Empty<XElement>());

            private readonly XElement[] _wrappers;
            private ContainerChain(XElement[] wrappers) => _wrappers = wrappers;

            public int Count => _wrappers.Length;
            public XElement this[int i] => _wrappers[i];

            public ContainerChain Append(XElement wrapper)
            {
                var next = new XElement[_wrappers.Length + 1];
                System.Array.Copy(_wrappers, next, _wrappers.Length);
                next[^1] = wrapper;
                return new ContainerChain(next);
            }

            /// <summary>True iff the two chains are the same length and reference the same wrapper elements in
            /// order (reference identity) — so runs nested in the identical hyperlink group together.</summary>
            public bool SameAs(ContainerChain other)
            {
                if (ReferenceEquals(this, other))
                    return true;
                if (_wrappers.Length != other._wrappers.Length)
                    return false;
                for (int i = 0; i < _wrappers.Length; i++)
                    if (!ReferenceEquals(_wrappers[i], other._wrappers[i]))
                        return false;
                return true;
            }
        }

        private readonly HashSet<string> _emittedMarkerKeys = new(StringComparer.Ordinal);
        private Dictionary<string, string>? _bookmarkNames;

        /// <summary>The identities (<see cref="MarkerKey"/>) of the always-kept markers the most recent
        /// <see cref="Slice"/> emitted.</summary>
        public IReadOnlyCollection<string> LastEmittedMarkerKeys => _emittedMarkerKeys;

        /// <summary>The identities (<see cref="MarkerKey"/>) of the always-kept markers at a position in
        /// [<paramref name="start"/>, <paramref name="end"/>] (both inclusive, as <see cref="Slice"/> takes them).</summary>
        public ISet<string> MarkerKeysBetween(int start, int end) => _segments
            .Where(seg => seg.IsZeroWidth && seg.AlwaysKeep && seg.Start >= start && seg.Start <= end)
            .Select(MarkerKey).OfType<string>().ToHashSet(StringComparer.Ordinal);

        /// <summary>The identity an always-kept marker shares with its copy on the other side: any field plumbing
        /// (a fine-rendered pair carries the same fields on both sides — a field-structure difference is a
        /// whole-paragraph replacement — so the right side's plumbing always stands in for the left side's), a
        /// bookmark endpoint by its bookmark's name, a comment range endpoint or reference by its comment id.
        /// Null for anything else.</summary>
        private string? MarkerKey(Segment seg)
        {
            var element = seg.OtherChild ?? seg.Element;
            if (FieldPlumbingKeep(element.Name))
                return "field";
            if (element.Name == W.bookmarkStart)
                return "bookmark:" + (string?)element.Attribute(W.name);
            if (element.Name == W.bookmarkEnd)
            {
                _bookmarkNames ??= element.AncestorsAndSelf().Last().Descendants(W.bookmarkStart)
                    .GroupBy(start => (string?)start.Attribute(W.id) ?? "")
                    .ToDictionary(group => group.Key, group => (string?)group.First().Attribute(W.name) ?? "",
                        StringComparer.Ordinal);
                return _bookmarkNames.TryGetValue((string?)element.Attribute(W.id) ?? "", out var name)
                    ? "bookmark:" + name
                    : null;
            }
            if (element.Name == W.commentRangeStart || element.Name == W.commentRangeEnd ||
                element.Name == W.commentReference)
                return "comment:" + (string?)element.Attribute(W.id);
            return seg.EmptyControl > 0 ? "control:" + seg.EmptyControl : null;
        }

        private sealed class Segment
        {
            public Segment(XElement element, int start, int end, SegmentKind kind)
            {
                Element = element;
                Start = TextStart = start;
                End = TextEnd = end;
                Kind = kind;
            }

            public XElement Element { get; }
            public int Start { get; set; }
            public int End { get; set; }
            public int TextStart { get; set; }
            public int TextEnd { get; set; }
            public int AtomCount { get; set; }
            public SegmentKind Kind { get; }
            public XElement? TextChild { get; init; }
            public XElement? OtherChild { get; init; }
            public ContainerChain Chain { get; init; } = ContainerChain.Empty;
            public bool IsZeroWidth => Start == End;

            /// <summary>True for a structural marker that must NEVER be dropped at an op boundary — a
            /// <c>w:bookmarkStart</c>/<c>w:bookmarkEnd</c>. Unlike a content zero-width (footnote ref, drawing,
            /// tab), a bookmark marker is NOT a diff token (rule N3 strips it from the token stream), so the
            /// token-driven <c>includeStart/EndZeroWidth</c> ownership flags are blind to it and a boundary
            /// bookmark would otherwise fall through the cracks (neither op claims it) — orphaning the bookmark
            /// and dangling every cross-reference that targets it. An always-keep marker is taken anywhere in
            /// the op's <c>[start,end]</c> (boundaries inclusive); the per-model <see cref="_claimedSourceElements"/>
            /// set still guarantees exactly-once emission, and <c>NormalizeBookmarks</c> reconciles the
            /// del/ins-context duplicates a both-sides edit produces.</summary>
            public bool AlwaysKeep { get; set; }

            /// <summary>For an inline content control or smart tag that shows nothing, its place among all those of the
            /// paragraph, from 1. Otherwise 0.</summary>
            public int EmptyControl { get; set; }
        }
    }
}
